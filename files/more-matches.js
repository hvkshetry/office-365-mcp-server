/** What a file search adds to Microsoft Search's exact answer: files holding some of the words, and scanned PDFs. */
const { callGraphAPI } = require('../utils/graph-api');
const { searchScans } = require('./scan-index');

/**
 * ANY_WORD_RULE: Microsoft Search returns only files holding every word, so one wrong word finds nothing. When a
 * query finds fewer than ANY_WORD_BELOW files, the same words are searched once more, any of them matching, and the
 * extra files are listed after the exact ones under their own heading. Both file searches use it: `files` search and the
 * `search` tool. On 79 live questions about our own
 * documents (2026-12-14) the right file was in the answer for 66% instead of 47%, and empty answers fell from 12 to 1.
 */
const ANY_WORD_BELOW = 10;
const COMMON_WORDS = new Set(('the a an of for in on at to and or is are was were be been what which who whom where '
  + 'when why how much many does did do has have had with by from it its that this these those as under per into than '
  + 'then must should can could will would there their they we our you your').split(' '));

/**
 * A query's plain words and its property filters (filetype:pdf, author:x); quotes, brackets, AND and OR are dropped.
 * Null for a query that excludes something: its words alone would return that.
 */
function queryParts(query) {
  if (/\b(NOT|NEAR|ONEAR|XRANK)\b|(^|[\s(])-["\w]/.test(query)) return null;
  const filters = new Map();
  const rest = query.replace(/\b([A-Za-z]+)(:|[<>]=?|=)\s*("[^"]*"|[^\s()]+)/g, (filter, property) => {
    const key = property.toLowerCase();
    filters.set(key, [...(filters.get(key) || []), filter]);
    return ' ';
  });
  const words = [...new Set(rest.replace(/\b(AND|OR)\b/g, ' ').match(/[\p{L}\p{N}][\p{L}\p{N}_.\-/]*/gu) || [])]
    .filter(word => word.length > 1 && !COMMON_WORDS.has(word.toLowerCase()));
  return { words, filters };
}

/** The any-word form of a query, its filters still holding. Null when there are not two words to choose between. */
function anyWordQuery(query) {
  const { words, filters } = queryParts(query) || { words: [] };
  if (words.length < 2) return null;
  return [words.map(word => `"${word}"`), ...filters.values()].map(any => `(${any.join(' OR ')})`).join(' AND ');
}

/** The words to look for in scanned PDFs; none when the query asks for something the scan index cannot honour. */
function scanWords(query, fileTypes) {
  const pdf = type => type.toLowerCase().replace(/^\./, '') === 'pdf';
  if (fileTypes?.length && !fileTypes.some(pdf)) return [];
  const { words, filters } = queryParts(query) || { words: [], filters: new Map() };
  const onlyPdf = [...filters].every(([key, values]) => key === 'filetype'
    && values.some(value => pdf(value.replace(/^[^:=]*[:=]\s*/, '').replace(/"/g, ''))));
  return onlyPdf ? words : [];
}

function describeFile(file, index) {
  const driveInfo = file.parentReference?.driveId ? `\n   DriveID: ${file.parentReference.driveId}` : '';
  return `${index + 1}. ${file.name}
   Path: ${file.parentReference?.path || 'N/A'}
   WebURL: ${file.webUrl || 'N/A'}
   Modified: ${new Date(file.lastModifiedDateTime).toLocaleString()}
   ID: ${file.id}${driveInfo}`;
}

/**
 * {count, text} to append to an exact answer. `listed` is what that answer holds, `loosen` puts the caller's filters
 * back on the any-word query, and `scans: false` leaves scanned PDFs out where the caller filters by more than type.
 */
async function moreMatches(accessToken, { query, fileTypes, listed, limit, loosen, scans = true }) {
  const seen = new Set(listed.flatMap(file => [file.id, file.webUrl]).filter(Boolean));
  const anyWord = listed.length < Math.min(ANY_WORD_BELOW, limit) && anyWordQuery(query);
  let count = 0;
  let text = '';
  if (anyWord) {
    try {
      const response = await callGraphAPI(accessToken, 'POST', '/search/query', {
        requests: [{ entityTypes: ['driveItem'], query: { queryString: loosen(anyWord) }, from: 0, size: 25 }]
      }, {});
      const looser = (response.value?.[0]?.hitsContainers?.[0]?.hits || []).map(hit => hit.resource)
        .filter(file => !seen.has(file.id) && !seen.has(file.webUrl))
        .slice(0, limit - listed.length);
      if (looser.length) {
        text += `\n\nFiles matching only some of the words (best first; ${listed.length ? 'in addition to the above' : 'no file matches all of them'}):\n\n`
          + looser.map((file, index) => describeFile(file, listed.length + index)).join('\n\n');
        looser.forEach(file => seen.add(file.id).add(file.webUrl));
        count += looser.length;
      }
    } catch (error) {
      text += `\n\nThe any-word retry failed: ${error.message}`; // the exact answer stands
    }
  }
  const scanned = scans ? await searchScans(accessToken, scanWords(query, fileTypes), seen, limit) : { files: [], note: '' };
  if (scanned.files.length) {
    text += '\n\nScanned PDFs holding the words as pictures (read by machine, so check the page before relying on it):\n\n'
      + scanned.files.map(({ file, page, excerpt, copies }, index) =>
        `${describeFile(file, listed.length + count + index)}
   Page ${page}: "${excerpt}"${copies > 1 ? `\n   Identical copies: ${copies - 1} more` : ''}`).join('\n\n');
    count += scanned.files.length;
  }
  return { count, text: text + scanned.note };
}

module.exports = { describeFile, moreMatches };
