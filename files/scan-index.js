/**
 * SCAN_INDEX_RULE: Microsoft Search cannot read a PDF page that is only a picture. Where the nightly job
 * services/sharepoint-scan-index (PuranOS monorepo) has read those pages, both file searches look in its index too. The
 * index carries no SharePoint permissions, so a hit is shown only after Graph returns that file to the caller's own
 * sign-in; that also drops files moved or deleted since the last reading. A host without the index searches as before.
 */
const fs = require('fs');
const os = require('os');
const path = require('path');
const { callGraphAPI } = require('../utils/graph-api');

const SHOW = 10;
const CHECK = 30; // files asked of Graph at most, so a caller with little access does not wait on hundreds
const MAX_WORDS = 12;

const indexPath = () => process.env.SHAREPOINT_SCAN_INDEX
  || path.join(os.homedir(), '.local/share/puranos/sharepoint-scan-index/index.sqlite');

/** Scanned files holding most of the words, best first: [{content, page, words, text}] */
function matchScans(db, words) {
  const byWord = db.prepare('SELECT rowid, content, page, bm25(pages) AS score FROM pages WHERE pages MATCH ? ORDER BY score LIMIT 3000');
  const found = new Map();
  for (const word of words) {
    for (const row of byWord.all(`"${word.replace(/"/g, '""')}"`)) {
      const file = found.get(row.content) || { content: row.content, words: new Map(), pages: new Map() };
      found.set(row.content, file);
      file.words.set(word, Math.max(file.words.get(word) || 0, -row.score));
      const page = file.pages.get(row.rowid) || { rowid: row.rowid, page: row.page, words: 0 };
      page.words += 1;
      file.pages.set(row.rowid, page);
    }
  }
  const needed = words.length <= 2 ? words.length : Math.ceil(words.length * 0.6);
  const total = file => [...file.words.values()].reduce((a, b) => a + b, 0);
  return [...found.values()]
    .filter(file => file.words.size >= needed)
    .sort((a, b) => b.words.size - a.words.size || total(b) - total(a))
    .map(file => ({
      content: file.content,
      found: file.words.size,
      best: [...file.pages.values()].sort((a, b) => b.words - a.words || a.page - b.page)[0]
    }));
}

function excerpt(text, words) {
  const flat = text.replace(/\s+/g, ' ');
  const at = words.map(word => flat.toLowerCase().indexOf(word.toLowerCase())).filter(i => i >= 0);
  const start = Math.max(0, Math.min(...(at.length ? at : [0])) - 40);
  return flat.slice(start, start + 180).trim();
}

/** {files: [{file, page, found, excerpt, copies}], note}; `skip` holds the ids and links listed already. */
async function searchScans(accessToken, words, skip, limit = SHOW) {
  const file = indexPath();
  if (!words.length || !fs.existsSync(file)) return { files: [], note: '' };
  const wanted = words.slice(0, MAX_WORDS);
  let db;
  try {
    const { DatabaseSync } = process.getBuiltinModule('node:sqlite');
    db = new DatabaseSync(file, { readOnly: true });
    const copiesOf = db.prepare('SELECT drive, item, url FROM files WHERE content = ? ORDER BY modified DESC');
    const textOf = db.prepare('SELECT text FROM pages WHERE rowid = ?');
    const candidates = matchScans(db, wanted)
      .map(hit => ({ ...hit, copies: copiesOf.all(hit.content) }))
      .filter(hit => hit.copies.length && !hit.copies.some(copy => skip.has(copy.item) || skip.has(copy.url)));
    const files = [];
    let unchecked = null;
    for (let i = 0; i < Math.min(candidates.length, CHECK) && files.length < SHOW; i += SHOW) {
      const checked = await Promise.all(candidates.slice(i, i + SHOW).map(async hit => {
        for (const copy of hit.copies.slice(0, 3)) {
          try {
            const item = await callGraphAPI(accessToken, 'GET', `/drives/${copy.drive}/items/${copy.item}`, null,
              { $select: 'id,name,webUrl,lastModifiedDateTime,parentReference' });
            return { file: item, page: hit.best.page, found: hit.found, copies: hit.copies.length,
              excerpt: excerpt(textOf.get(hit.best.rowid)?.text || '', wanted) };
          } catch (error) {
            // Gone, or not this caller's to see: say nothing about it. Any other failure is reported without the name.
            if (![403, 404, 410].includes(error.statusCode || error.status)) unchecked = error.message;
          }
        }
        return null;
      }));
      files.push(...checked.filter(Boolean));
    }
    return { files: files.slice(0, Math.min(SHOW, limit)),
      note: unchecked ? `\n\nSome scanned files could not be checked and are not shown: ${unchecked}` : '' };
  } catch (error) {
    return { files: [], note: `\n\nScanned PDFs were not searched: ${error.message}` };
  } finally {
    db?.close();
  }
}

module.exports = { searchScans };
