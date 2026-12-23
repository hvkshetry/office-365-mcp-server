/**
 * Email search - unified search with three-tier fallback strategy
 * Tier 1: Microsoft Search API (most powerful, relevance ranking)
 * Tier 2: Graph $search with KQL
 * Tier 3: $filter parameter (most reliable fallback)
 */

const { ensureAuthenticated } = require('../auth');
const { callGraphAPI } = require('../utils/graph-api');
const { validateId } = require('../utils/validate');
const config = require('../config');
const { getFolderIdByName } = require('./folders');
const { withMailStructuredContent } = require('./results');

// MAIL_SEARCH_RULE (G3 item 3 of the shared fixes, 2026-12-05): a mail search was not evidence of absence. The
// fallback matched subject lines only and every tier returned one page whatever maxResults asked. Now every tier
// follows Graph paging (@odata.nextLink, or Microsoft Search's from/size) up to maxResults (1..MAIL_SEARCH_LIMIT,
// default 25; at most MAIL_SEARCH_MAX_PAGES pages), the plain-text fallback reads message bodies (a subject $filter
// over the whole scope plus a scan of subject, body and sender text of up to MAIL_BODY_SCAN_LIMIT messages in the
// date window, newest first where Graph allows the sort), and every result states what was searched: fields, engine, pages, messages scanned and
// whether the scan covered its whole window (structuredContent.searched and the text).
// MAIL_WORDS_RULE (2026-12-23): several plain words went out as one exact phrase, which mostly found nothing. They now
// ask for mail that holds ALL the words, in any order; when the index holds none, for mail that holds ANY of them,
// and the result says so. A "quoted phrase" stays whole; KQL is sent as written.
const MAIL_SEARCH_RULE = 'email/search.MAIL_SEARCH_RULE: every tier pages to maxResults; the plain-text fallback '
  + 'scans bodies; every result states what was searched (fields, engine, pages, scanned, window complete)';
const MAIL_SEARCH_LIMIT = 1000;          // Graph message $search's own service ceiling
const MAIL_SEARCH_DEFAULT = 25;
const MAIL_PAGE_SIZE = 250;
const MAIL_SEARCH_MAX_PAGES = 40;
const MAIL_BODY_SCAN_LIMIT = 1000;
const MAIL_BODY_SCAN_PAGE = 100;
const INDEX_FIELDS = ['subject', 'body', 'from'];
const ORDER_ANCHOR_FILTER = 'receivedDateTime ge 1900-01-01T00:00:00Z';

function resultLimit(maxResults) {
  const n = Number(maxResults);
  if (maxResults === undefined || maxResults === null || maxResults === '' || !Number.isFinite(n) || n < 1) {
    return MAIL_SEARCH_DEFAULT;
  }
  return Math.min(Math.floor(n), MAIL_SEARCH_LIMIT);
}

// An absolute @odata.nextLink carries no /users/<mailbox>/ path for graph-api to anchor on; keep the first page's.
function anchorHeaders(endpoint) {
  const match = String(endpoint || '').match(/^\/?users\/([^/?#]+)\//i);
  if (!match) return {};
  let mailbox = match[1];
  try { mailbox = decodeURIComponent(mailbox); } catch (error) { /* keep as given */ }
  return { 'X-AnchorMailbox': mailbox };
}

// Follow @odata.nextLink until `limit` values, no next page, an empty page or MAIL_SEARCH_MAX_PAGES pages.
async function collectPages(accessToken, endpoint, queryParams, limit, headers = {}) {
  const values = [];
  let pages = 0;
  let next = null;
  for (;;) {
    const response = next
      ? await callGraphAPI(accessToken, 'GET', next, null, {}, { ...anchorHeaders(endpoint), ...headers })
      : await callGraphAPI(accessToken, 'GET', endpoint, null, queryParams, headers);
    pages += 1;
    const batch = Array.isArray(response?.value) ? response.value : [];
    values.push(...batch);
    next = response?.['@odata.nextLink'] || null;
    if (!next || batch.length === 0 || values.length >= limit || pages >= MAIL_SEARCH_MAX_PAGES) break;
  }
  return { values: values.slice(0, limit), pages, hasMore: Boolean(next) || values.length > limit };
}

function searchTerms(text) {
  return String(text || '')
    .split(/\s+/)
    .map(t => t.replace(/^["']+|["']+$/g, '').toLowerCase())
    .filter(Boolean);
}

const COMMON_WORDS = new Set(['a', 'an', 'and', 'are', 'as', 'at', 'by', 'for', 'from', 'in', 'is', 'of', 'on', 'or',
  'the', 'to', 'with']);
const KQL_WORDS = new Set(['AND', 'OR', 'NOT', 'NEAR', 'ONEAR', 'XOR', 'WORDS']);

// The words a plain query is searched by (MAIL_WORDS_RULE): a quoted phrase is one word (a quote mark after a digit is
// an inch mark), punctuation around a word goes, a repeat counts once. Lower-case common words are left out, and
// named, while two other words remain; else the query stays one phrase ("pump A", "IS 456").
function plainWords(query) {
  const words = new Map();
  for (const match of String(query || '').matchAll(/(?<!\d)"([^"]+)"|[^\s"]+/g)) {
    const word = (match[1] || match[0]).replace(/^[^\p{L}\p{N}]+|[^\p{L}\p{M}\p{N}*]+$/gu, '');
    if (/[\p{L}\p{N}]/u.test(word) && !words.has(word.toLowerCase())) words.set(word.toLowerCase(), word);
  }
  const all = [...words.values()];
  const telling = all.filter(word => !COMMON_WORDS.has(word.toLowerCase()));
  if (telling.length > 1) {
    return { words: all.filter(word => !COMMON_WORDS.has(word)), leftOut: all.filter(word => COMMON_WORDS.has(word)) };
  }
  if (telling.length === 1 && /\s/.test(telling[0])) return { words: telling, leftOut: [] };   // for "gas engine"
  return { words: all.length === 1 ? all : [], leftOut: [] };
}

// A plain word goes bare, so its plural is found too; a phrase, a tag and a word KQL reserves go in quotes.
function kqlWord(word) {
  return /^[\p{L}\p{M}\p{N}]+\*?$/u.test(word) && !KQL_WORDS.has(word) ? word : `"${word}"`;
}

function windowText(startDate, endDate) {
  if (!startDate && !endDate) return 'no date window (newest first)';
  return `received ${startDate ? `from ${parseRelativeDate(startDate)}` : ''}`
    + `${startDate && endDate ? ' ' : ''}${endDate ? `to ${parseRelativeDate(endDate)}` : ''}`;
}

/**
 * Unified email search handler - single powerful search with automatic optimization
 */
async function handleEmailSearch(args) {
  const {
    query,           // Required: KQL or natural language
    from,            // Optional: sender email filter
    to,              // Optional: recipient email filter
    subject,         // Optional: subject line filter
    hasAttachments,  // Optional: boolean
    isRead,          // Optional: boolean
    importance,      // Optional: high/normal/low
    startDate,       // Optional: ISO or relative (7d/1w/1m/1y)
    endDate,         // Optional: ISO or relative
    folderId,        // Optional: folder ID to search in
    folderName,      // Optional: folder name (auto-converts to ID)
    maxResults,      // Optional: 1..1000 (default 25); every tier pages to it (MAIL_SEARCH_RULE)
    useRelevance = false, // Optional: relevance vs date sort
    includeDeleted = false // Optional: include deleted items
  } = args;

  // Handle empty query string - skip $search and use $filter directly
  const isEmptyQuery = !query || query === "" || (typeof query === 'string' && query.trim() === "");
  // from/to/hasAttachments/importance cannot be expressed in a Graph message $filter without a
  // "restriction or sort order is too complex" 400 (from/to also fail the filter node itself);
  // they must ride the KQL $search path, which Graph returns already date-sorted.
  const usesKqlOnly = !!(from || to || hasAttachments !== undefined || importance);
  const limit = resultLimit(maxResults);

  try {
    const accessToken = await ensureAuthenticated();

    // Handle folder filtering
    const { mailbox } = args;
    let searchEndpoint = `${config.getMailboxPrefix(mailbox)}/messages`;
    let folderToSearch = null;

    if (folderId) {
      validateId(folderId, 'folderId');
      folderToSearch = folderId;
    } else if (folderName) {
      // Convert folder name to ID
      folderToSearch = await getFolderIdByName(accessToken, folderName, mailbox);
      if (!folderToSearch) {
        return {
          content: [{
            type: "text",
            text: `Folder '${folderName}' not found. Check folder name or use folderId.`
          }]
        };
      }
    }

    if (folderToSearch) {
      searchEndpoint = `${config.getMailboxPrefix(mailbox)}/mailFolders/${folderToSearch}/messages`;
    }

    // If query is empty, route by predicate type: from/to/hasAttachments/importance go through
    // $search (Graph rejects them in $filter); pure date/status stay on the $filter path.
    if (isEmptyQuery) {
      if (usesKqlOnly) {
        const kqlOnly = buildKQLQuery({ query: '', from, to, subject, hasAttachments, isRead, importance, startDate, endDate });
        console.error(`Empty query with $search-only predicate(s), using $search: ${kqlOnly}`);
        try {
          return await searchUsingGraphSearch(accessToken, {
            query: kqlOnly,
            endpoint: searchEndpoint,
            maxResults: limit,
            allowEmpty: true
          });
        } catch (error) {
          // There is no second tier for these predicates — Graph rejects from/to/hasAttachments/
          // importance in a $filter. Say that, rather than letting a transient 503 surface as a
          // bare error the caller cannot act on or distinguish from an empty mailbox.
          console.error('Graph $search failed on a $search-only predicate set:', error.message);
          return { isError: true, content: [{ type: "text", text:
            `Email search failed (${error.message}). from/to/hasAttachments/importance `
            + `cannot fall back to a subject filter, so no second attempt was made. This is NOT `
            + `evidence the mailbox is empty; retry, or search by a distinctive keyword instead.` }] };
        }
      }
      console.error('Empty query detected, using $filter directly');
      return await searchUsingFilter(accessToken, {
        query: '',
        subject,
        isRead,
        startDate,
        endDate,
        endpoint: searchEndpoint,
        maxResults: limit
      });
    }

    // Several plain words: mail with all of them, then mail with any of them (MAIL_WORDS_RULE)
    const { words, leftOut } = isKQLFormat(query) ? { words: [], leftOut: [] } : plainWords(query);
    const passes = words.length > 1 ? ['all', 'any'] : [null];
    console.error(`Search endpoint: ${searchEndpoint}`);

    // Dates belong in the KQL expression too. Routing text + dates directly to
    // $filter silently discards body matches before a full-text search is tried.

    // Three-tier execution strategy
    // External mailbox: skip Tier 1 (/search/query) which doesn't scope to other users
    // and returns immutable IDs incompatible with read/get_attachment across mailboxes.
    // Tier 2 ($search on the scoped REST endpoint) handles external mailboxes correctly.

    let failure = null;
    for (const match of passes) {
      const passLimit = match === 'any' ? Math.min(limit, MAIL_SEARCH_DEFAULT) : limit;
      const kqlQuery = buildKQLQuery({
        query, words, match, from, to, subject, hasAttachments, isRead, importance, startDate, endDate
      });
      const matched = match && { kind: match, words, leftOut };
      console.error(`Unified search - KQL Query: ${kqlQuery}`);

      // Tier 1: Try Microsoft Search API (most powerful) - skip if folder or external mailbox
      if ((useRelevance || match || isComplexKQLQuery(kqlQuery)) && !folderToSearch
          && (!mailbox || mailbox === 'me')) {
        try {
          return await searchUsingMicrosoftSearchAPI(accessToken, {
            query: kqlQuery,
            maxResults: passLimit,
            useRelevance: useRelevance || match === 'any',   // the most relevant mail first
            includeDeleted,
            matched
          });
        } catch (error) {
          console.error('Microsoft Search API failed, falling back:', error.message);
        }
      }

      // Tier 2: Try $search with KQL
      try {
        return await searchUsingGraphSearch(accessToken, {
          query: kqlQuery,
          endpoint: searchEndpoint,
          maxResults: passLimit,
          allowEmpty: usesKqlOnly && match !== 'all',
          matched
        });
      } catch (error) {
        failure = error;
        if (!error.isEmptyResult) break;     // a failed search says nothing about the mail: do not widen it
      }
    }

    console.error('Graph $search failed, falling back to $filter:', failure.message);

    // Why Tier 2 gave up, carried into the Tier 3 result text. Silently degrading from a
    // body-capable search to a subject-only one produces an answer that LOOKS authoritative
    // and is not: a caller reads "no emails found" as "the mailbox has nothing", when in
    // fact bodies were never read. A transient 401/429/5xx must not be indistinguishable
    // from a genuine empty mailbox.
    const degradedBecause = failure.isEmptyResult
      ? `$search matched nothing${words.length > 1 ? ', for all the words or for any of them' : ''}`
      : `$search failed (${failure.message || 'unknown error'})`;

    // from/to/hasAttachments/importance cannot fall back to $filter (Graph 400); a $search
    // error here means no usable result, so return empty rather than a mis-broadened $filter.
    if (usesKqlOnly || isKQLFormat(query || '')) {
      return { isError: !failure.isEmptyResult, content: [{ type: "text", text:
        `Search returned no usable results (${degradedBecause}; KQL or from/to/hasAttachments/`
        + `importance predicates cannot fall back to a subject filter, so no second attempt was made).`
        + (failure.isEmptyResult ? '' : ' The mailbox search failed; this is not evidence of absence.') }] };
    }

    // Tier 3: a subject $filter over the whole scope plus a body scan of the window (MAIL_SEARCH_RULE)
    return await searchUsingFilterAndBodyScan(accessToken, {
      query,
      from,
      to,
      subject,
      hasAttachments,
      isRead,
      importance,
      startDate,
      endDate,
      endpoint: searchEndpoint,
      maxResults: limit,
      degradedBecause
    });
  } catch (error) {
    console.error('Error in unified email search:', error);
    return {
      isError: true,
      content: [{ type: "text", text: `Error in email search: ${error.message}` }]
    };
  }
}

// ============== SEARCH HELPER FUNCTIONS ==============

/**
 * Build KQL query from parameters
 */
function buildKQLQuery(params) {
  let kql = [];

  if (!params.query || params.query === '' || params.query.trim() === '') {
    // Don't add any query term for empty queries
  } else if (isKQLFormat(params.query)) {
    // Bracketed: AND binds before OR, so "a OR b" would leave the sender and date limits on b alone
    kql.push(/\sOR\s/.test(params.query) ? `(${params.query})` : params.query);
  } else if (params.match) {
    kql.push(`(${params.words.map(kqlWord).join(params.match === 'any' ? ' OR ' : ' AND ')})`);
  } else if (params.query !== '*') {
    const word = params.words?.[0] || params.query;
    kql.push(`(subject:"${word}" OR body:"${word}" OR from:"${word}")`);
  }

  if (params.from) {
    const froms = Array.isArray(params.from) ? params.from : [params.from];
    kql.push(froms.length === 1 ? `from:${froms[0]}` : `(${froms.map((f) => `from:${f}`).join(' OR ')})`);
  }
  if (params.to) {
    const tos = Array.isArray(params.to) ? params.to : [params.to];
    kql.push(tos.length === 1 ? `to:${tos[0]}` : `(${tos.map((t) => `to:${t}`).join(' OR ')})`);
  }
  if (params.subject && !isKQLFormat(params.query)) {
    kql.push(`subject:"${params.subject}"`);
  }
  if (params.hasAttachments !== undefined) {
    kql.push(`hasattachment:${params.hasAttachments}`);
  }
  if (params.isRead !== undefined) {
    kql.push(`isread:${params.isRead}`);
  }
  if (params.importance) {
    kql.push(`importance:${params.importance}`);
  }

  if (params.startDate) {
    const date = parseRelativeDate(params.startDate);
    kql.push(`received>=${date}`);
  }
  if (params.endDate) {
    const date = parseRelativeDate(params.endDate);
    kql.push(`received<=${date}`);
  }

  return kql.length > 0 ? kql.join(' AND ') : '';
}

/**
 * Check if query contains KQL operators
 */
function isKQLFormat(query = '') {
  const kqlOperators = [
    ':',      // Property separator
    ' AND ',  // Boolean AND
    ' OR ',   // Boolean OR
    ' NOT ',  // Boolean NOT
    'from:',
    'to:',
    'subject:',
    'body:',
    'hasattachment:',
    'isread:',
    'importance:',
    'received:'
  ];

  // Operators are upper case in KQL: "terms and conditions" is three plain words. A minus before a word leaves it out.
  const kqlPatterns = [
    /(^|\s)-\p{L}/u,
    /\sO?NEAR(\([^)]*\))?\s/,
    /^OR\s+/,
    /^AND\s+/,
    /^NOT\s+/,
    /\sOR\s+/,
    /\sAND\s+/,
    /\sNOT\s+/
  ];

  return kqlOperators.some(op => query.includes(op)) ||
         kqlPatterns.some(pattern => pattern.test(query));
}

/**
 * Check if query is complex enough to warrant Microsoft Search API
 */
function isComplexKQLQuery(query) {
  const operatorCount = (query.match(/ AND | OR | NOT /g) || []).length;
  const hasDateRange = query.includes('received>=') || query.includes('received<=');
  const hasMultipleFilters = (query.match(/:/g) || []).length > 2;

  return operatorCount > 1 || hasDateRange || hasMultipleFilters;
}

/**
 * Parse relative date strings like '7d', '1w', '1m', '1y'
 */
function parseRelativeDate(dateStr) {
  if (dateStr.match(/^\d{4}-\d{2}-\d{2}/)) {
    return dateStr;
  }

  if (dateStr.match(/^\d+[dwmy]$/)) {
    const num = parseInt(dateStr);
    const unit = dateStr.slice(-1);
    const date = new Date();

    switch(unit) {
      case 'd':
        date.setDate(date.getDate() - num);
        break;
      case 'w':
        date.setDate(date.getDate() - (num * 7));
        break;
      case 'm':
        date.setMonth(date.getMonth() - num);
        break;
      case 'y':
        date.setFullYear(date.getFullYear() - num);
        break;
    }

    return date.toISOString().split('T')[0];
  }

  return dateStr;
}

// What a several-word search matched (MAIL_WORDS_RULE): mail with only some of the words never reads as a full match.
// Its words are looked for in everything the index holds of a mail, attachments included, not three fields alone.
const WORD_FIELDS = [...INDEX_FIELDS, 'other indexed text such as attachments'];

function matchedFields(matched) {
  if (!matched) return { fields: INDEX_FIELDS };
  return { fields: WORD_FIELDS, match: matched.kind === 'any' ? 'any word' : 'all words', words: matched.words,
    ...(matched.leftOut.length > 0 ? { wordsLeftOut: matched.leftOut } : {}) };
}

function matchedText(matched, found) {
  if (!matched) return `${found}\n`;
  const words = matched.words.join(', ');
  const leftOut = matched.leftOut.length > 0 ? ` Common words left out: ${matched.leftOut.join(', ')}.` : '';
  return matched.kind === 'any'
    ? `NO EMAIL FOUND WITH ALL THE WORDS (${words}).${leftOut} These hold at least one of them, perhaps in an `
      + `attachment, so check each.\n${found}\n`
    : `${found}\nWith all the words, in any order: ${words}.${leftOut} Put them in quotes for the exact phrase.\n`;
}

/**
 * Search using Microsoft Search API for relevance ranking; pages with from/size to maxResults.
 */
async function searchUsingMicrosoftSearchAPI(accessToken, params) {
  const { query, maxResults, useRelevance, includeDeleted, matched } = params;
  const limit = resultLimit(maxResults);
  const hits = [];
  let pages = 0;
  let more = false;
  let total = null;
  for (;;) {
    const searchPayload = {
      requests: [
        {
          entityTypes: ["message"],
          query: {
            queryString: query
          },
          from: hits.length,
          size: limit - hits.length,
          fields: ["subject", "from", "toRecipients", "receivedDateTime", "hasAttachments", "id", "bodyPreview", "importance", "isRead"],
          enableTopResults: useRelevance
        }
      ]
    };
    const response = await callGraphAPI(
      accessToken,
      'POST',
      'search/query',
      searchPayload
    );
    pages += 1;
    const container = response?.value?.[0]?.hitsContainers?.[0];
    const page = container?.hits || [];
    hits.push(...page);
    more = !!container?.moreResultsAvailable;
    if (typeof container?.total === 'number') total = container.total;
    if (!more || page.length === 0 || hits.length >= limit || pages >= MAIL_SEARCH_MAX_PAGES) break;
  }

  if (hits.length === 0) {
    // Fall through to the next tier rather than terminating. Tier 1 only runs for
    // "complex" (e.g. multi-word) queries, so returning a terminal empty result here
    // meant multi-word searches never reached the $search or $filter tiers at all,
    // while single-word searches — which skip Tier 1 — found matches fine. The caller
    // saw a confident "No emails found" for a mailbox that did contain the message.
    // Tier 2 does the same thing, and the caller already catches and falls back.
    console.error('Microsoft Search API returned 0 hits, falling back');
    throw new Error('No results from Microsoft Search API, trigger fallback');
  }

  const kept = hits.slice(0, limit);
  const emails = kept.map(hit => summarizeEmail(hit.resource, hit.hitId));
  const emailsList = emails.map((email, index) => formatSearchEmail(email, kept[index].resource)).join('\n');

  const sortNote = useRelevance ? ' (sorted by relevance)' : ' (sorted by date)';
  const coverage = searchCoverage('microsoft-search', kept.length, limit,
    more || hits.length > limit || (total !== null && total > kept.length), pages,
    { engine: 'Microsoft Search index', query, ...matchedFields(matched) });

  return withMailStructuredContent({
    structuredContent: { ...coverage, emails },
    content: [{
      type: "text",
      text: `${matchedText(matched, `Found ${kept.length} emails${sortNote}:`)}${coverage.note}\n\n${emailsList}`
    }]
  });
}

/**
 * Search using Graph API $search parameter; follows @odata.nextLink to maxResults.
 */
async function searchUsingGraphSearch(accessToken, params) {
  const { query, endpoint, maxResults, allowEmpty = false, matched } = params;
  const limit = resultLimit(maxResults);

  const queryParams = {
    // Quote the OData string AND escape its inner KQL phrase quotes. Merely
    // wrapping a query such as subject:"Banthar" produces an invalid request.
    $search: JSON.stringify(query),
    $top: Math.min(limit, MAIL_PAGE_SIZE),
    $select: config.EMAIL_SELECT_FIELDS
  };

  const { values, pages, hasMore } = await collectPages(accessToken, endpoint, queryParams, limit);
  const searched = { engine: 'Graph $search index', query, ...matchedFields(matched) };

  if (values.length === 0) {
    if (allowEmpty) {
      // Predicates like from:/to:/hasattachment:/importance: are only expressible via $search
      // (a $filter on them triggers a Graph "too complex" 400), so there is no $filter fallback
      // to attempt — a genuine empty result is the answer.
      const coverage = searchCoverage('graph-search', 0, limit, false, pages, searched);
      return withMailStructuredContent({
        structuredContent: { ...coverage, emails: [] },
        content: [{ type: "text", text: "No emails found matching your search (the $search index covers "
          + `${matched ? 'subject, body, sender and other indexed text' : 'subject, body and sender'}).\n`
          + coverage.note }]
      });
    }
    console.error('Graph $search returned 0 results, falling back to $filter');
    // Flagged so the caller can tell "Graph looked and found nothing" apart from "Graph
    // errored and we never looked". Both used to arrive as the same bare throw.
    const empty = new Error('No results from $search, trigger fallback');
    empty.isEmptyResult = true;
    throw empty;
  }

  const emails = values.map(email => summarizeEmail(email));
  const emailsList = emails.map((email, index) => formatSearchEmail(email, values[index])).join('\n');

  const coverage = searchCoverage('graph-search', values.length, limit, hasMore, pages, searched);
  return withMailStructuredContent({
    structuredContent: { ...coverage, emails },
    content: [{
      type: "text",
      text: `${matchedText(matched, `Found ${values.length} emails:`)}${coverage.note}\n\n${emailsList}`
    }]
  });
}

// The subject/isRead/date $filter of the fallback and of an explicit subject-only search.
function buildFilterQuery({ query, subject, isRead, startDate, endDate }, { subjectTerms = true } = {}) {
  const filters = [];
  // Tokenise multi-word queries. `contains()` is a literal substring match, so a
  // multi-word query used whole ("Air Products PRISM membrane") only matches a subject
  // containing that exact run of characters — which almost never happens, and the caller
  // gets a bare "No emails found" that reads like an empty mailbox. AND the terms
  // instead so word order and intervening words don't matter.
  const termFilters = (text) =>
    String(text)
      .split(/\s+/)
      .filter(Boolean)
      .map(t => `contains(subject, '${t.replace(/'/g, "''")}')`);
  if (subjectTerms && query && query !== '' && query !== '*') {
    filters.push(...termFilters(query));
  }
  if (subjectTerms && subject) {
    filters.push(...termFilters(subject));
  }
  // Dates lead the other non-text predicates: Graph requires a $orderby property to come first in $filter.
  if (startDate) {
    filters.push(`receivedDateTime ge ${parseRelativeDate(startDate)}T00:00:00Z`);
  }
  if (endDate) {
    filters.push(`receivedDateTime le ${parseRelativeDate(endDate)}T23:59:59Z`);
  }
  if (isRead !== undefined) {
    filters.push(`isRead eq ${isRead ? 'true' : 'false'}`);
  }
  return filters;
}

function filterQueryParams(filters, endpoint, top, select) {
  // Graph API rejects $orderby combined with contains() in $filter
  // ("The restriction or sort order is too complex for this operation")
  const hasContainsFilter = filters.some(f => f.includes('contains('));
  const hasFolderSpecificEndpoint = endpoint && endpoint.includes('mailFolders');
  const queryParams = { $top: top, $select: select };
  if (!hasContainsFilter && (!hasFolderSpecificEndpoint || filters.length === 0)) {
    queryParams.$orderby = 'receivedDateTime desc';
    // An $orderby property must lead the $filter ("InefficientFilter" otherwise): an isRead-only filter gets an
    // always-true receivedDateTime bound in front of it.
    if (filters.length > 0 && !filters[0].startsWith('receivedDateTime')) {
      filters = [ORDER_ANCHOR_FILTER, ...filters];
    }
  }
  if (filters.length > 0) {
    queryParams.$filter = filters.join(' and ');
  }
  return queryParams;
}

/**
 * Explicit subject-only (or date/status-only) search: $filter, paged to maxResults.
 */
async function searchUsingFilter(accessToken, params) {
  // NOTE: from/to/hasAttachments/importance are intentionally NOT handled here. They are routed
  // through the KQL $search path upstream (handleEmailSearch), because a Graph message $filter on
  // those properties returns "The restriction or sort order is too complex for this operation"
  // (and to/from fail the filter node outright). This function builds $filter only for text
  // (contains), isRead, and date-range predicates.
  const { endpoint, maxResults } = params;
  const limit = resultLimit(maxResults);
  const filters = buildFilterQuery(params);
  const queryParams = filterQueryParams(filters, endpoint, Math.min(limit, MAIL_PAGE_SIZE), config.EMAIL_SELECT_FIELDS);
  const { values, pages, hasMore } = await collectPages(accessToken, endpoint, queryParams, limit);
  const hasText = filters.some(f => f.includes('contains('));
  const coverage = searchCoverage('subject-filter', values.length, limit, hasMore, pages, {
    engine: 'Graph $filter', fields: hasText ? ['subject'] : [], filter: queryParams.$filter || null
  });

  if (values.length === 0) {
    const searched = queryParams.$filter ? `subject-line match on: ${queryParams.$filter}` : 'no text predicate';
    return withMailStructuredContent({
      structuredContent: { ...coverage, emails: [] },
      content: [{
        type: "text",
        text: `No emails found (filter searched SUBJECT LINES ONLY — ${searched}).\n`
            + `Message bodies were NOT searched; pass the words as query to search bodies too.\n${coverage.note}`
      }]
    });
  }

  const emails = values.map(email => summarizeEmail(email));
  const emailsList = emails.map((email, index) => formatSearchEmail(email, values[index])).join('\n');
  return withMailStructuredContent({
    structuredContent: { ...coverage, emails },
    content: [{
      type: "text",
      text: `Found ${values.length} emails (filter, SUBJECT LINES ONLY${hasText ? '' : ': no text predicate'}).\n`
          + `${coverage.note}\n\n${emailsList}`
    }]
  });
}

/**
 * The plain-text fallback when $search failed or matched nothing (MAIL_SEARCH_RULE): a subject $filter over the
 * whole scope, plus a scan of the subject, body and sender text of up to MAIL_BODY_SCAN_LIMIT messages in the date
 * window (newest first unless a folder filter forbids the sort). Their matches are merged; the result says what each
 * part covered, why the scan stopped, and claims evidence of absence only for a fully read window with search words.
 */
async function searchUsingFilterAndBodyScan(accessToken, params) {
  const { query, subject, isRead, startDate, endDate, endpoint, maxResults, degradedBecause } = params;
  const limit = resultLimit(maxResults);

  const filters = buildFilterQuery(params);
  const subjectParams = filterQueryParams(filters, endpoint, Math.min(limit, MAIL_PAGE_SIZE), config.EMAIL_SELECT_FIELDS);
  const subjectPart = await collectPages(accessToken, endpoint, subjectParams, limit);

  const queryTerms = searchTerms(query).filter(t => t !== '*');
  const subjectTerms = searchTerms(subject);
  const scanFilters = buildFilterQuery(params, { subjectTerms: false });
  const scanParams = filterQueryParams(scanFilters, endpoint, MAIL_BODY_SCAN_PAGE,
    'id,subject,from,receivedDateTime,hasAttachments,importance,isRead,body');
  const scan = { scanned: 0, pages: 0, windowComplete: false, matches: [], error: null, stoppedBy: null };
  const newestFirst = Boolean(scanParams.$orderby);
  try {
    let next = null;
    for (;;) {
      const response = next
        ? await callGraphAPI(accessToken, 'GET', next, null, {},
          { ...anchorHeaders(endpoint), Prefer: 'outlook.body-content-type="text"' })
        : await callGraphAPI(accessToken, 'GET', endpoint, null, scanParams,
          { Prefer: 'outlook.body-content-type="text"' });
      scan.pages += 1;
      const batch = Array.isArray(response?.value) ? response.value : [];
      let truncated = false;
      for (const message of batch) {
        if (scan.scanned >= MAIL_BODY_SCAN_LIMIT) { truncated = true; scan.stoppedBy = 'scan-limit'; break; }
        scan.scanned += 1;
        const subjectText = String(message.subject || '').toLowerCase();
        const sender = message.from?.emailAddress || {};
        const text = [subjectText, String(message.body?.content || '').toLowerCase(),
          String(sender.address || '').toLowerCase(), String(sender.name || '').toLowerCase()].join('\n');
        if (queryTerms.every(t => text.includes(t)) && subjectTerms.every(t => subjectText.includes(t))) {
          scan.matches.push(message);
        }
      }
      next = response?.['@odata.nextLink'] || null;
      if (truncated) break;                       // messages of this page left unread: the window is not complete
      if (!next) {
        scan.windowComplete = true;
        break;
      }
      if (batch.length === 0) { scan.stoppedBy = 'empty-page'; break; }
      if (scan.scanned >= MAIL_BODY_SCAN_LIMIT) { scan.stoppedBy = 'scan-limit'; break; }
      if (scan.pages >= MAIL_SEARCH_MAX_PAGES) { scan.stoppedBy = 'page-cap'; break; }
    }
  } catch (error) {
    scan.error = (error && error.message) || 'unknown error';
    scan.stoppedBy = 'error';
  }

  const seen = new Set();
  const merged = [];
  for (const message of [...subjectPart.values, ...scan.matches]) {
    const key = message.id || `${message.subject}|${message.receivedDateTime}`;
    if (seen.has(key)) continue;
    seen.add(key);
    merged.push(message);
  }
  merged.sort((a, b) => String(b.receivedDateTime || '').localeCompare(String(a.receivedDateTime || '')));
  const kept = merged.slice(0, limit);

  const window = windowText(startDate, endDate);
  const which = newestFirst ? 'the newest' : 'the first (folder order, not newest-first)';
  const stopText = {
    'scan-limit': `stopped at the scan limit of ${MAIL_BODY_SCAN_LIMIT}`,
    'page-cap': `stopped at the page cap of ${MAIL_SEARCH_MAX_PAGES} page(s)`,
    'empty-page': 'stopped at an empty page with more pages listed',
  }[scan.stoppedBy] || 'stopped early';
  const scanSummary = scan.error
    ? (scan.scanned > 0
      ? `subject, body and sender text of ${which} ${scan.scanned} message(s) (${window}) before the body scan FAILED `
        + `(${scan.error}): the rest of the window's bodies were NOT read`
      : `the body scan FAILED (${scan.error}): message bodies were NOT searched`)
    : `subject, body and sender text of ${scan.scanned} message(s) (${window}; `
      + (scan.windowComplete
        ? 'every message in the window was read)'
        : `only ${which} ${scan.scanned} were read, ${stopText}: the rest of the window's bodies were NOT read)`);
  const searchedText = `Searched: subject lines over the whole scope (Graph $filter${subjectParams.$filter ? `: ${subjectParams.$filter}` : ''}`
    + `, ${subjectPart.pages} page(s)${subjectPart.hasMore ? ', more exist' : ''}) and ${scanSummary}.`
    + (degradedBecause ? ` Fell back because ${degradedBecause}.` : '');
  const scanComplete = !scan.error && scan.windowComplete;
  // An unread part of the window can hold matches: the result is limited, whatever was returned.
  const hasMore = subjectPart.hasMore || merged.length > limit || !scanComplete;
  const coverage = searchCoverage('filter-and-body-scan', kept.length, limit, hasMore,
    subjectPart.pages + scan.pages, {
      engine: 'Graph $filter + client body scan',
      fields: scan.scanned > 0 ? ['subject', 'body', 'from'] : ['subject'],
      filter: subjectParams.$filter || null,
      bodyScan: {
        messagesScanned: scan.scanned, scanLimit: MAIL_BODY_SCAN_LIMIT, window,
        windowComplete: scanComplete, newestFirst, stoppedBy: scan.stoppedBy, error: scan.error
      },
      terms: { query: queryTerms, subject: subjectTerms },
      fellBackBecause: degradedBecause || null
    });
  const noTerms = queryTerms.length === 0 && subjectTerms.length === 0;
  const evidence = noTerms
    ? 'No search words were given, so this lists messages and says nothing about absence.'
    : (scanComplete && !hasMore
      ? 'Within that window every message was read, so absence there is evidence.'
      : 'This is not a complete search, so absence is not evidence.');

  if (kept.length === 0) {
    return withMailStructuredContent({
      structuredContent: { ...coverage, emails: [] },
      content: [{ type: "text", text: `No emails found. ${searchedText}\n${evidence}` }]
    });
  }

  const emails = kept.map(email => summarizeEmail(email));
  const emailsList = emails.map((email, index) => formatSearchEmail(email, kept[index])).join('\n');
  return withMailStructuredContent({
    structuredContent: { ...coverage, emails },
    content: [{
      type: "text",
      text: `Found ${kept.length} emails (fallback). ${searchedText}\n${evidence}\n${coverage.note}\n\n${emailsList}`
    }]
  });
}

function summarizeEmail(email, fallbackId) {
  const from = email.from?.emailAddress?.address
    || (typeof email.from === 'string' ? email.from : null)
    || 'Unknown sender';
  return {
    id: email.id || fallbackId || 'Not available',
    subject: email.subject || '(No subject)',
    from,
    receivedDateTime: email.receivedDateTime || null,
    hasAttachments: !!email.hasAttachments
  };
}

function formatSearchEmail(email, source) {
  const attachments = email.hasAttachments ? ' 📎' : '';
  const importance = source.importance ? ` [${source.importance}]` : '';
  const unread = source.isRead === false ? ' *' : '';
  const date = email.receivedDateTime ? new Date(email.receivedDateTime).toLocaleString() : 'Unknown date';
  return `- ${email.subject}${attachments}${importance}${unread}\n  From: ${email.from}\n  Date: ${date}\n  ID: ${email.id}\n`;
}

// A result is not a completeness claim unless it says so. Graph message $search has a service ceiling of 1,000
// results even when the mailbox has more matches. `searched` states what was searched (MAIL_SEARCH_RULE).
function searchCoverage(method, returned, pageLimit, hasMore, pages = 1, searched = {}) {
  const limited = hasMore || returned >= pageLimit;
  return {
    method, returned, pageLimit, hasMore, limited, pages,
    serviceLimit: method === 'graph-search' ? MAIL_SEARCH_LIMIT : null,
    searched: { method, ...searched, pages },
    note: limited
      ? `PARTIAL SEARCH: returned ${returned} (limit ${pageLimit}, ${pages} page(s)); additional matches may exist. Raise maxResults (up to ${MAIL_SEARCH_LIMIT}) or narrow the date range or query before claiming completeness.`
      : `Every match this search returned is listed (${pages} page(s)); a search index can lag new mail.`
  };
}

// Deprecated search functions kept for internal compatibility
async function searchEmailsBasic(accessToken, params) {
  const { query, from, subject, maxResults, mailbox } = params;

  let searchQuery = query;
  if (from) searchQuery = `from:${from} AND ${searchQuery}`;
  if (subject) searchQuery = `subject:${subject} AND ${searchQuery}`;

  const queryParams = {
    $search: JSON.stringify(searchQuery),
    $top: maxResults,
    $select: config.EMAIL_SELECT_FIELDS
  };

  const response = await callGraphAPI(
    accessToken,
    'GET',
    `${config.getMailboxPrefix(mailbox)}/messages`,
    null,
    queryParams
  );

  if (!response.value || response.value.length === 0) {
    return {
      content: [{ type: "text", text: "No emails found matching your search." }]
    };
  }

  const emails = response.value.map(email => summarizeEmail(email));
  const emailsList = emails.map((email, index) => formatSearchEmail(email, response.value[index])).join('\n');

  return {
    content: [{
      type: "text",
      text: `Found ${response.value.length} emails:\n\n${emailsList}`
    }]
  };
}

async function searchEmailsEnhanced(accessToken, params) {
  const { query, maxResults, mailbox } = params;

  const searchPayload = {
    requests: [
      {
        entityTypes: ["message"],
        query: {
          queryString: query
        },
        size: maxResults,
        fields: ["subject", "from", "receivedDateTime", "hasAttachments", "id"]
      }
    ]
  };

  try {
    const response = await callGraphAPI(
      accessToken,
      'POST',
      'search/query',
      searchPayload
    );

    const hits = response.value[0]?.hitsContainers[0]?.hits || [];

    if (hits.length === 0) {
      return {
        content: [{ type: "text", text: "No emails found matching your search." }]
      };
    }

    const emailsList = hits.map(hit => {
      const resource = hit.resource;
      const attachments = resource.hasAttachments ? ' 📎' : '';
      const emailId = resource.id || hit.hitId || 'Not available';
      const fromAddress = resource.from?.emailAddress?.address || resource.from || 'Unknown sender';
      return `- ${resource.subject}${attachments}\n  From: ${fromAddress}\n  Date: ${new Date(resource.receivedDateTime).toLocaleString()}\n  ID: ${emailId}\n`;
    }).join('\n');

    return {
      content: [{
        type: "text",
        text: `Found ${hits.length} emails using enhanced search:\n\n${emailsList}`
      }]
    };
  } catch (error) {
    return await searchEmailsBasic(accessToken, params);
  }
}

async function searchEmailsSimple(accessToken, params) {
  const { query, filterType = 'subject', maxResults, mailbox } = params;

  let filterQuery;
  switch (filterType) {
    case 'from':
      filterQuery = `from/emailAddress/address eq '${query}'`;
      break;
    case 'body':
      filterQuery = `contains(body/content, '${query}')`;
      break;
    case 'subject':
    default:
      filterQuery = `contains(subject, '${query}')`;
      break;
  }

  const queryParams = {
    $filter: filterQuery,
    $top: maxResults,
    $select: config.EMAIL_SELECT_FIELDS,
    $orderby: 'receivedDateTime desc'
  };

  const response = await callGraphAPI(
    accessToken,
    'GET',
    `${config.getMailboxPrefix(mailbox)}/messages`,
    null,
    queryParams
  );

  if (!response.value || response.value.length === 0) {
    return {
      content: [{ type: "text", text: "No emails found matching your search." }]
    };
  }

  const emails = response.value.map(email => summarizeEmail(email));
  const emailsList = emails.map((email, index) => formatSearchEmail(email, response.value[index])).join('\n');

  return {
    content: [{
      type: "text",
      text: `Found ${response.value.length} emails:\n\n${emailsList}`
    }]
  };
}

module.exports = {
  handleEmailSearch,
  MAIL_SEARCH_RULE,
  MAIL_SEARCH_LIMIT,
  MAIL_SEARCH_MAX_PAGES,
  MAIL_BODY_SCAN_LIMIT
};
