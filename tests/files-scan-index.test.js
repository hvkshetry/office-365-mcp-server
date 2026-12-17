/** SCAN_INDEX_RULE (files/scan-index.js): a scanned PDF is shown only when the caller's own sign-in can open it. */
const { describe, it, expect, beforeEach, afterAll } = require('@jest/globals');
const fs = require('fs');
const os = require('os');
const path = require('path');

jest.mock('../auth', () => ({ ensureAuthenticated: jest.fn() }));
jest.mock('../utils/graph-api');

const { ensureAuthenticated } = require('../auth');
const { callGraphAPI } = require('../utils/graph-api');
const { filesTools } = require('../files');
const search = async args => (await filesTools.find(t => t.name === 'files')
  .handler({ operation: 'search', ...args })).content[0].text;

const folder = fs.mkdtempSync(path.join(os.tmpdir(), 'scan-index-'));
const file = path.join(folder, 'index.sqlite');
const { DatabaseSync } = process.getBuiltinModule('node:sqlite');
const db = new DatabaseSync(file);
db.exec(`CREATE TABLE files(drive TEXT, item TEXT, url TEXT, modified TEXT, content TEXT);
  CREATE VIRTUAL TABLE pages USING fts5(text, content UNINDEXED, page UNINDEXED, tokenize='porter unicode61');
  INSERT INTO files VALUES('d1','open','https://x/po.pdf','2026-01-02','A'),('d1','hr','https://x/salary.pdf','2026-01-03','B'),
    ('d2','copy','https://x/copy.pdf','2026-01-04','A');
  INSERT INTO pages VALUES('Weighbridge purchase order 77 for Jyoti',  'A', 3),('weighbridge operator salary purchase','B',1);`);
db.close();
afterAll(() => fs.rmSync(folder, { recursive: true, force: true }));

describe('files search in scanned PDFs', () => {
  let readable;
  let found;
  beforeEach(() => {
    jest.resetAllMocks();
    process.env.SHAREPOINT_SCAN_INDEX = file;
    ensureAuthenticated.mockResolvedValue('token');
    readable = { open: 'po.pdf' };
    found = [];
    callGraphAPI.mockImplementation(async (token, method, endpoint) => {
      if (endpoint === '/search/query') return { value: [{ hitsContainers: [{ total: found.length, hits: found }] }] };
      const id = endpoint.split('/').pop();
      if (readable[id] instanceof Error) throw readable[id];
      if (!readable[id]) throw Object.assign(new Error(`no access to ${id}`), { statusCode: 403 });
      return { id, name: readable[id], webUrl: 'u', lastModifiedDateTime: '2026-01-01', parentReference: { driveId: 'd1', path: '/POs' } };
    });
  });

  it('shows the page, from a copy the caller can open, and nothing at all about a file they cannot', async () => {
    const text = await search({ query: 'weighbridge purchase' });
    expect(text).toContain('1. po.pdf');
    expect(text).toContain('Page 3: "Weighbridge purchase order 77');
    expect(text).not.toMatch(/salary|hr\b|no access|could not be checked/);
  });

  it('answers as if there were no index when the caller may open none of the files', async () => {
    readable = {};
    expect(await search({ query: 'weighbridge' })).toBe('No files found matching your search.');
  });

  it('does not repeat a file Microsoft Search listed', async () => {
    found = [{ resource: { id: 'open', name: 'po.pdf', lastModifiedDateTime: '2026-01-01' } }];
    expect((await search({ query: 'weighbridge purchase' })).match(/po\.pdf/g)).toHaveLength(1);
  });

  it('leaves the index out where it cannot honour the query', async () => {
    for (const args of [{ query: 'weighbridge NOT order' }, { query: 'weighbridge author:x' },
      { query: 'weighbridge', fileTypes: ['docx'] }, { query: 'weighbridge', searchScope: 'me' }]) {
      callGraphAPI.mockClear();
      await search(args);
      expect(callGraphAPI.mock.calls.filter(c => c[2].startsWith('/drives/'))).toEqual([]);
    }
  });

  it('reaches the search tool too, with the any-word retry, for files and not for mail', async () => {
    const { searchTools } = require('../search');
    const unified = async args => (await searchTools.find(t => t.name === 'search').handler(args)).content[0].text;
    const text = await unified({ query: 'weighbridge purchase', fileTypes: ['pdf'] });
    expect(text).toContain('No file matches every word.');
    expect(text).toContain('1. po.pdf');
    const retry = callGraphAPI.mock.calls.filter(c => c[2] === '/search/query')[1][3].requests[0].query.queryString;
    expect(retry).toBe('("weighbridge" OR "purchase") AND (filetype:pdf)');
    found = [{ resource: { id: 'list-item', name: 'po.pdf', webUrl: 'https://x/po.pdf' } }]; // the same file as a list row
    expect((await unified({ query: 'weighbridge purchase' })).match(/ID: open/g)).toBeNull();
    callGraphAPI.mockClear();
    await unified({ query: 'weighbridge purchase', entityTypes: ['message'] });
    expect(callGraphAPI).toHaveBeenCalledTimes(1);
  });

  it('says so, without a name, when a check fails, and searches as before without an index', async () => {
    readable = { open: new Error('throttled'), copy: new Error('throttled') };
    const text = await search({ query: 'weighbridge' });
    expect(text).toContain('could not be checked and are not shown: throttled');
    expect(text).not.toMatch(/po\.pdf|salary/);
    process.env.SHAREPOINT_SCAN_INDEX = path.join(folder, 'none');
    expect(await search({ query: 'weighbridge' })).toBe('No files found matching your search.');
  });
});
