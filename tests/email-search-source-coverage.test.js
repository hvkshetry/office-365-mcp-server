const { describe, expect, it, afterEach } = require('@jest/globals');

const message = {
  id: 'fixture-id', subject: 'Drawing review',
  from: { emailAddress: { address: 'engineer@example.com' } },
  receivedDateTime: '2026-09-21T12:00:00Z', isRead: true, importance: 'normal'
};

function setup() {
  jest.resetModules();
  jest.spyOn(console, 'error').mockImplementation(() => {});
  const callGraphAPI = jest.fn().mockResolvedValue({ value: [message] });
  jest.doMock('../auth', () => ({ ensureAuthenticated: jest.fn().mockResolvedValue('fixture-token') }));
  jest.doMock('../utils/graph-api', () => ({ callGraphAPI }));
  return { callGraphAPI, search: require('../email/search').handleEmailSearch };
}

afterEach(() => jest.restoreAllMocks());

describe('mail search results survive clients that prefer structuredContent', () => {
  const emails = [
    { ...message, id: 'message-one', hasAttachments: true },
    { ...message, id: 'message-two', subject: 'Second result', hasAttachments: false }
  ];

  it.each(['microsoft-search', 'graph-search', 'subject-filter'])(
    'includes every ID and the listing in %s results', async (method) => {
      const { search, callGraphAPI } = setup();
      let args;
      if (method === 'microsoft-search') {
        callGraphAPI.mockResolvedValue({ value: [{ hitsContainers: [{
          hits: emails.map(resource => ({ resource })), total: 2
        }] }] });
        args = { query: 'drawing', useRelevance: true };
      } else {
        callGraphAPI.mockResolvedValue({ value: emails });
        args = method === 'graph-search'
          ? { from: 'engineer@example.com' }
          : { subject: 'Drawing' };
      }

      const result = await search(args);
      expect(result.structuredContent).toMatchObject({ method, returned: 2 });
      expect(result.structuredContent.text).toBe(result.content[0].text);
      expect(result.structuredContent.emails).toEqual(emails.map(email => ({
        id: email.id,
        subject: email.subject,
        from: email.from.emailAddress.address,
        receivedDateTime: email.receivedDateTime,
        hasAttachments: email.hasAttachments
      })));
      for (const email of emails) {
        expect(result.structuredContent.text).toContain(email.id);
      }
    }
  );

  it('uses the same Microsoft Search hitId fallback in both representations', async () => {
    const { search, callGraphAPI } = setup();
    const { id, ...resource } = message;
    callGraphAPI.mockResolvedValue({ value: [{ hitsContainers: [{
      hits: [{ hitId: 'fallback-message-id', resource }]
    }] }] });
    const result = await search({ query: 'drawing', useRelevance: true });
    expect(result.structuredContent.emails[0].id).toBe('fallback-message-id');
    expect(result.structuredContent.text).toContain('ID: fallback-message-id');
  });
});

describe('source-review searches preserve full-text predicates and disclose bounds', () => {
  it('escapes KQL phrase quotes inside the Graph search string', async () => {
    const { search, callGraphAPI } = setup();
    await search({ query: 'Banthar', mailbox: 'engineer@example.com' });
    const encoded = callGraphAPI.mock.calls[0][4].$search;
    expect(JSON.parse(encoded)).toBe('(subject:"Banthar" OR body:"Banthar" OR from:"Banthar")');
    expect(encoded).toContain('\\"Banthar\\"');
  });

  // MAIL_WORDS_RULE: several plain words went out as one exact phrase and mostly found nothing
  const searches = calls => calls.map(c => JSON.parse(c[4].$search));

  it('asks for mail with all the words, in any order, and keeps a quoted phrase whole', async () => {
    const { search, callGraphAPI } = setup();
    const result = await search({ query: 'the "gas engine" quote, for Pump-12', from: 'engineer@example.com',
      mailbox: 'engineer@example.com' });
    expect(searches(callGraphAPI.mock.calls)).toEqual(
      ['("gas engine" AND quote AND "Pump-12") AND from:engineer@example.com']);
    expect(result.structuredContent.searched).toMatchObject({ match: 'all words',
      words: ['gas engine', 'quote', 'Pump-12'], wordsLeftOut: ['the', 'for'] });
    expect(result.content[0].text).toMatch(/^Found 1 emails.*\nWith all the words, in any order: .*left out: the, for/);
  });

  it('asks for any of the words only when no mail holds them all, and says so first', async () => {
    const { search, callGraphAPI } = setup();
    callGraphAPI.mockResolvedValueOnce({ value: [] });
    const result = await search({ query: 'terms and conditions', startDate: '2026-09-01',
      mailbox: 'engineer@example.com' });
    expect(searches(callGraphAPI.mock.calls)).toEqual(['(terms AND conditions) AND received>=2026-09-01',
      '(terms OR conditions) AND received>=2026-09-01']);
    expect(result.structuredContent.searched.match).toBe('any word');
    expect(result.content[0].text).toMatch(/^NO EMAIL FOUND WITH ALL THE WORDS \(terms, conditions\)/);
  });

  it.each([
    // A letter or a number that says which one is part of the name: dropping it would find every pump
    ['pump a', '(subject:"pump a" OR body:"pump a" OR from:"pump a")'],
    ['IS 456', '(subject:"IS 456" OR body:"IS 456" OR from:"IS 456")'],
    ['for "gas engine"', '(subject:"gas engine" OR body:"gas engine" OR from:"gas engine")'],
    ['Phase A motor', '(Phase AND A AND motor)'],
    ['पानी की टंकी,', '(पानी AND की AND टंकी)'],
    ['2" pipe 4" valve', '(2 AND pipe AND 4 AND valve)'],
    ['pump NEAR quote', 'pump NEAR quote'],
    ['pump -spam', 'pump -spam'],
    ['invoice OR receipt', '(invoice OR receipt)']
  ])('sends %s as %s', async (query, sent) => {
    const { search, callGraphAPI } = setup();
    await search({ query, mailbox: 'engineer@example.com' });
    expect(searches(callGraphAPI.mock.calls)).toEqual([sent]);
  });

  it('does not widen a search that failed: the subject and body scan for all the words takes over', async () => {
    const { search, callGraphAPI } = setup();
    callGraphAPI.mockRejectedValueOnce(new Error('service unavailable'));
    const result = await search({ query: 'drawing review', mailbox: 'engineer@example.com' });
    expect(callGraphAPI.mock.calls.filter(c => c[4]?.$search)).toHaveLength(1);
    expect(result.structuredContent.method).toBe('filter-and-body-scan');
  });

  it('keeps text plus dates on full-text search, including body matches', async () => {
    const { search, callGraphAPI } = setup();
    await search({ query: 'Sterling', startDate: '2026-09-01', mailbox: 'engineer@example.com' });
    const params = callGraphAPI.mock.calls[0][4];
    expect(JSON.parse(params.$search)).toContain('body:"Sterling"');
    expect(JSON.parse(params.$search)).toContain('received>=2026-09-01');
    expect(params.$filter).toBeUndefined();
  });

  it('does not reinterpret failed explicit KQL as subject terms', async () => {
    const { search, callGraphAPI } = setup();
    callGraphAPI.mockRejectedValue(new Error('service unavailable'));
    const result = await search({ query: 'Banthar AND from:shekhar', mailbox: 'engineer@example.com' });
    expect(result.isError).toBe(true);
    expect(callGraphAPI).toHaveBeenCalledTimes(1);
    expect(result.content[0].text).toContain('not evidence of absence');
  });

  it('reports a genuine empty KQL result without broadening the query', async () => {
    const { search, callGraphAPI } = setup();
    callGraphAPI.mockResolvedValue({ value: [] });
    const result = await search({ query: 'subject:fixture AND from:nobody', mailbox: 'engineer@example.com' });
    expect(result.isError).toBe(false);
    expect(callGraphAPI).toHaveBeenCalledTimes(1);
  });

  it('marks a failed sender-only search as an error, not an empty mailbox', async () => {
    const { search, callGraphAPI } = setup();
    callGraphAPI.mockRejectedValue(new Error('service unavailable'));
    const result = await search({ from: 'engineer@example.com' });
    expect(result.isError).toBe(true);
    expect(result.content[0].text).toContain('Email search failed');
    expect(callGraphAPI).toHaveBeenCalledTimes(1);
  });

  it('follows nextLink and marks a result partial when the page cap stops it (MAIL_SEARCH_RULE)', async () => {
    const { search, callGraphAPI } = setup();
    let n = 0;
    callGraphAPI.mockImplementation(async () => ({ value: [{ ...message, id: `m${n++}` }],
      '@odata.nextLink': 'https://graph.microsoft.com/v1.0/next' }));
    const { MAIL_SEARCH_MAX_PAGES } = require('../email/search');
    const result = await search({ query: 'Banthar', mailbox: 'engineer@example.com', maxResults: 1000 });
    expect(callGraphAPI).toHaveBeenCalledTimes(MAIL_SEARCH_MAX_PAGES);
    expect(result.structuredContent).toMatchObject({ limited: true, hasMore: true, pageLimit: 1000,
      returned: MAIL_SEARCH_MAX_PAGES, pages: MAIL_SEARCH_MAX_PAGES, serviceLimit: 1000 });
    expect(result.content[0].text).toContain('PARTIAL SEARCH');
  });

  it('marks a filled page partial even when the service omits nextLink', async () => {
    const { search } = setup();
    const result = await search({ query: 'Banthar', mailbox: 'engineer@example.com', maxResults: 1 });
    expect(result.structuredContent.limited).toBe(true);
  });

  it('falls back to a subject filter plus a body scan, and says so', async () => {
    const { search, callGraphAPI } = setup();
    callGraphAPI.mockRejectedValueOnce(new Error('invalid search'));
    const result = await search({ query: 'Drawing', mailbox: 'engineer@example.com' });
    expect(result.structuredContent.method).toBe('filter-and-body-scan');
    expect(result.structuredContent.searched.fields).toEqual(['subject', 'body', 'from']);
    expect(result.content[0].text).toContain('$search failed (invalid search)');
  });

  it('supports a subject predicate with no query field', async () => {
    const { search, callGraphAPI } = setup();
    const result = await search({ from: 'engineer@example.com', subject: 'Control Philosophy' });
    expect(result.isError).not.toBe(true);
    expect(JSON.parse(callGraphAPI.mock.calls[0][4].$search)).toContain('subject:"Control Philosophy"');
  });

  it('reports Microsoft Search pagination too', async () => {
    const { search, callGraphAPI } = setup();
    callGraphAPI.mockResolvedValue({ value: [{ hitsContainers: [{ hits: [{ resource: message }], moreResultsAvailable: true, total: 8 }] }] });
    const result = await search({ query: 'Banthar', useRelevance: true });
    expect(result.structuredContent).toMatchObject({ method: 'microsoft-search', hasMore: true, limited: true });
  });
});

// MAIL_SEARCH_RULE (G3 item 3, 2026-12-05): paging to maxResults, a body-reading fallback, a stated coverage.
describe('mail search pages to maxResults and reads bodies in the fallback', () => {
  const at = (i) => `2026-11-${String(30 - (i % 28)).padStart(2, '0')}T12:00:00Z`;
  const msg = (i, extra = {}) => ({ ...message, id: `m${i}`, receivedDateTime: at(i), ...extra });

  it('fills maxResults across $search pages and anchors the nextLink on the mailbox', async () => {
    const { search, callGraphAPI } = setup();
    callGraphAPI
      .mockResolvedValueOnce({ value: Array.from({ length: 250 }, (_, i) => msg(i)),
        '@odata.nextLink': 'https://graph.microsoft.com/v1.0/users/engineer@example.com/messages?$skiptoken=x' })
      .mockResolvedValueOnce({ value: Array.from({ length: 250 }, (_, i) => msg(250 + i)),
        '@odata.nextLink': 'https://graph.microsoft.com/v1.0/next2' });
    const result = await search({ query: 'Banthar', mailbox: 'engineer@example.com', maxResults: 300 });
    expect(callGraphAPI).toHaveBeenCalledTimes(2);
    expect(callGraphAPI.mock.calls[1][2]).toContain('$skiptoken=x');
    expect(callGraphAPI.mock.calls[1][5]).toMatchObject({ 'X-AnchorMailbox': 'engineer@example.com' });
    expect(result.structuredContent).toMatchObject({ method: 'graph-search', returned: 300, pages: 2, limited: true });
    expect(result.structuredContent.searched).toMatchObject({ engine: 'Graph $search index', fields: ['subject', 'body', 'from'] });
  });

  it.each([[0, 25], [-5, 25], ['abc', 25], [null, 25], ['50', 50], [5000, 250]])(
    'reads maxResults %p as a first page of %p', async (maxResults, top) => {
      const { search, callGraphAPI } = setup();
      await search({ query: 'Banthar', mailbox: 'engineer@example.com', maxResults });
      expect(callGraphAPI.mock.calls[0][4].$top).toBe(top);
    });

  function fallbackHarness({ scanPages, scanError } = {}) {
    const { search, callGraphAPI } = setup();
    callGraphAPI.mockImplementation(async (_t, _m, path, _d, params = {}, headers = {}) => {
      if (params.$search) return { value: [] };                       // the index matched nothing
      if (headers.Prefer) {
        if (scanError) throw new Error(scanError);
        const page = path.includes('scan-page-') ? Number(path.split('scan-page-')[1]) : 0;
        if (scanPages[page] instanceof Error) throw scanPages[page];
        return scanPages[page];
      }
      return { value: [] };                                           // no subject line matches
    });
    return { search, callGraphAPI };
  }

  it('finds a match that is only in a body and says the whole window was read', async () => {
    const { search, callGraphAPI } = fallbackHarness({ scanPages: [
      { value: [msg(1, { subject: 'Re: site', body: { content: 'the signal exchange LIST is attached' } }),
                msg(2, { subject: 'other', body: { content: 'nothing here' } })],
        '@odata.nextLink': 'https://graph.microsoft.com/v1.0/scan-page-1' },
      { value: [msg(3, { subject: 'third', body: { content: 'signal exchange list rev 2' } })] }
    ] });
    const result = await search({ query: 'signal exchange list', mailbox: 'engineer@example.com', startDate: '2026-11-01' });
    const scanCall = callGraphAPI.mock.calls.find(c => c[5] && c[5].Prefer);
    expect(scanCall[4].$filter).toBe('receivedDateTime ge 2026-11-01T00:00:00Z');
    expect(scanCall[4].$select).toContain('body');
    expect(result.structuredContent.emails.map(e => e.id).sort()).toEqual(['m1', 'm3']);
    expect(result.structuredContent.searched.bodyScan).toMatchObject({ messagesScanned: 3, windowComplete: true });
    expect(result.content[0].text).toContain('every message in the window was read');
    expect(result.content[0].text).toContain('$search matched nothing');
    expect(result.content[0].text).toContain('absence there is evidence');
  });

  it('says older bodies were not read when the scan limit stops it', async () => {
    const { MAIL_BODY_SCAN_LIMIT } = require('../email/search');
    const pages = Array.from({ length: MAIL_BODY_SCAN_LIMIT / 100 + 1 }, (_, p) => ({
      value: Array.from({ length: 100 }, (_, i) => msg(p * 100 + i, { body: { content: 'unrelated' } })),
      '@odata.nextLink': `https://graph.microsoft.com/v1.0/scan-page-${p + 1}` }));
    const { search } = fallbackHarness({ scanPages: pages });
    const result = await search({ query: 'absent-term', mailbox: 'engineer@example.com' });
    expect(result.structuredContent.searched.bodyScan).toMatchObject({ messagesScanned: MAIL_BODY_SCAN_LIMIT, windowComplete: false });
    expect(result.structuredContent.searched.bodyScan).toMatchObject({ stoppedBy: 'scan-limit', newestFirst: true });
    expect(result.structuredContent.limited).toBe(true);
    expect(result.content[0].text).toContain(`only the newest ${MAIL_BODY_SCAN_LIMIT} were read, stopped at the scan limit`);
    expect(result.content[0].text).toContain('absence is not evidence');
  });

  it('reports a failed body scan as subject-only, never as evidence', async () => {
    const { search } = fallbackHarness({ scanError: 'API call failed with status 503' });
    const result = await search({ query: 'absent-term', mailbox: 'engineer@example.com' });
    expect(result.structuredContent.searched.fields).toEqual(['subject']);
    expect(result.content[0].text).toContain('body scan FAILED (API call failed with status 503)');
    expect(result.content[0].text).toContain('absence is not evidence');
  });

  it('keeps the matches and the count of a scan that fails part way, and calls the result partial', async () => {
    const { search } = fallbackHarness({ scanPages: [
      { value: [msg(1, { body: { content: 'pump datasheet' } }), msg(2, { body: { content: 'other' } })],
        '@odata.nextLink': 'https://graph.microsoft.com/v1.0/scan-page-1' },
      new Error('API call failed with status 429')
    ] });
    const result = await search({ query: 'datasheet', mailbox: 'engineer@example.com' });
    expect(result.structuredContent.emails.map(e => e.id)).toEqual(['m1']);
    expect(result.structuredContent.searched.fields).toEqual(['subject', 'body', 'from']);
    expect(result.structuredContent.searched.bodyScan).toMatchObject({ messagesScanned: 2, windowComplete: false, stoppedBy: 'error' });
    expect(result.structuredContent).toMatchObject({ hasMore: true, limited: true });
    expect(result.content[0].text).toContain('2 message(s) (no date window (newest first)) before the body scan FAILED');
    expect(result.content[0].text).toContain('absence is not evidence');
  });

  it('puts receivedDateTime first in a sorted isRead filter (Graph InefficientFilter)', async () => {
    const { search, callGraphAPI } = fallbackHarness({ scanPages: [{ value: [] }] });
    await search({ query: 'datasheet', mailbox: 'engineer@example.com', isRead: false });
    const scanCall = callGraphAPI.mock.calls.find(c => c[5] && c[5].Prefer);
    expect(scanCall[4]).toMatchObject({ $orderby: 'receivedDateTime desc',
      $filter: 'receivedDateTime ge 1900-01-01T00:00:00Z and isRead eq false' });
  });

  it('ANDs the query and subject words in the subject filter, so a subject-only hit is not a match', async () => {
    const { search, callGraphAPI } = fallbackHarness({ scanPages: [{ value: [] }] });
    await search({ query: 'alpha', subject: 'beta', mailbox: 'engineer@example.com' });
    const subjectCall = callGraphAPI.mock.calls.find(c => c[4] && c[4].$filter && !(c[5] && c[5].Prefer));
    expect(subjectCall[4].$filter).toBe("contains(subject, 'alpha') and contains(subject, 'beta')");
  });

  it('claims no evidence when no search words were given', async () => {
    const { search } = fallbackHarness({ scanPages: [{ value: [] }] });
    const result = await search({ query: '*', mailbox: 'engineer@example.com', startDate: '2026-11-01' });
    expect(result.structuredContent.method).toBe('filter-and-body-scan');
    expect(result.content[0].text).toContain('No search words were given');
    expect(result.content[0].text).not.toContain('absence there is evidence');
  });
});
