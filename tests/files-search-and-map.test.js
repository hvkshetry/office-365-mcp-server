/**
 * Regressions for the two confirmed `files` defects.
 *
 * #38 — search issued exactly one /search/query and reported that page's length
 *       as the answer. A Minster manuals folder holding 51 PDFs came back as 20
 *       with nothing indicating the other 31 existed. A manual resolver built on
 *       that silently misses files.
 *
 * #36 — files_map_sharepoint_path built a path from regex heuristics and
 *       announced "mapped successfully" without ever touching the filesystem.
 *       On a host with no sync client every returned path was fiction.
 */

const { describe, it, expect, beforeEach } = require('@jest/globals');

jest.mock('../auth', () => ({ ensureAuthenticated: jest.fn() }));
jest.mock('../utils/graph-api');

const { ensureAuthenticated } = require('../auth');
const { callGraphAPI } = require('../utils/graph-api');
const { filesTools } = require('../files');
const config = require('../config');
process.env.SHAREPOINT_SCAN_INDEX = '/nonexistent'; // these tests are about Microsoft Search alone

const filesHandler = filesTools.find(t => t.name === 'files').handler;
const mapHandler = filesTools.find(t => t.name === 'files_map_sharepoint_path').handler;

/** One /search/query page of `n` driveItem hits. */
function page(n, { total, more, startAt = 0 }) {
  return {
    value: [{
      hitsContainers: [{
        total,
        moreResultsAvailable: more,
        hits: Array.from({ length: n }, (_, i) => ({
          resource: {
            id: `id${startAt + i}`,
            name: `manual-${startAt + i}.pdf`,
            webUrl: `https://example.sharepoint.com/manual-${startAt + i}.pdf`,
            lastModifiedDateTime: '2026-08-01T00:00:00Z',
            parentReference: { driveId: 'drive1', path: '/Manuals' }
          }
        }))
      }]
    }]
  };
}

describe('files search any-word retry (ANY_WORD_RULE)', () => {
  beforeEach(() => {
    jest.resetAllMocks();
    ensureAuthenticated.mockResolvedValue('mock-access-token');
  });
  const sent = () => callGraphAPI.mock.calls.map(c => c[3].requests[0].query.queryString);

  it('adds files matching some of the words, after the exact ones and without repeats', async () => {
    callGraphAPI
      .mockResolvedValueOnce(page(1, { total: 1, more: false }))
      .mockResolvedValueOnce(page(3, { total: 3, more: false }));
    const text = (await filesHandler({
      operation: 'search', query: 'the Alfa decanter quotation', fileTypes: ['pdf']
    })).content[0].text;
    expect(sent()).toEqual(['the Alfa decanter quotation AND (filetype:pdf)',
      '("Alfa" OR "decanter" OR "quotation") AND (filetype:pdf)']);
    expect(text.match(/ID: id0\b/g)).toHaveLength(1);
    expect(text.indexOf('manual-0.pdf')).toBeLessThan(text.indexOf('matching only some of the words'));
    expect(text).toContain('3. manual-2.pdf');
  });

  it('says that no file holds every word when only the retry finds any', async () => {
    callGraphAPI
      .mockResolvedValueOnce(page(0, { total: 0, more: false }))
      .mockResolvedValueOnce(page(2, { total: 2, more: false }));
    const text = (await filesHandler({ operation: 'search', query: 'pump datasheet' })).content[0].text;
    expect(text).toContain('Found 0 files matching every word.');
    expect(text).toContain('no file matches all of them');
  });

  it('loosens a query in search syntax but keeps its filters', async () => {
    callGraphAPI
      .mockResolvedValueOnce(page(0, { total: 0, more: false }))
      .mockResolvedValueOnce(page(1, { total: 1, more: false }));
    await filesHandler({
      operation: 'search', query: '"feed pump" AND (quote OR AMC) author:"A B" (filetype:pdf OR filetype:docx)'
    });
    expect(sent()[1]).toBe('("feed" OR "pump" OR "quote" OR "AMC") AND (author:"A B") AND (filetype:pdf OR filetype:docx)');
  });

  it('does not loosen one word or a query that excludes something', async () => {
    for (const query of ['PO-1234', 'PO-1234 filetype:pdf', 'pump NOT valve', 'pump datasheet -valve', 'pump datasheet -"check valve"']) {
      callGraphAPI.mockClear();
      callGraphAPI.mockResolvedValueOnce(page(0, { total: 0, more: false }));
      await filesHandler({ operation: 'search', query });
      expect(callGraphAPI).toHaveBeenCalledTimes(1);
    }
  });

  it('keeps the exact answer, and says so, when the retry fails', async () => {
    callGraphAPI
      .mockResolvedValueOnce(page(1, { total: 1, more: false }))
      .mockRejectedValueOnce(new Error('throttled'));
    const text = (await filesHandler({ operation: 'search', query: 'pump datasheet' })).content[0].text;
    expect(text).toContain('manual-0.pdf');
    expect(text).toContain('any-word retry failed: throttled');
  });
});

describe('files search pagination (#38)', () => {
  beforeEach(() => {
    jest.clearAllMocks();
    ensureAuthenticated.mockResolvedValue('mock-access-token');
  });

  it('pages until maxResults is satisfied rather than returning one page', async () => {
    callGraphAPI
      .mockResolvedValueOnce(page(25, { total: 51, more: true, startAt: 0 }))
      .mockResolvedValueOnce(page(25, { total: 51, more: true, startAt: 25 }))
      .mockResolvedValueOnce(page(1, { total: 51, more: false, startAt: 50 }));

    const result = await filesHandler({
      operation: 'search', query: 'manual', fileTypes: ['pdf'], maxResults: 60
    });
    const text = result.content[0].text;

    expect(callGraphAPI).toHaveBeenCalledTimes(3);
    expect(text).toContain('Found 51 files');
    expect(text).toContain('manual-50.pdf');
    expect(text).not.toContain('TRUNCATED');
  });

  it('advances the from offset instead of refetching page one', async () => {
    callGraphAPI
      .mockResolvedValueOnce(page(25, { total: 51, more: true, startAt: 0 }))
      .mockResolvedValueOnce(page(25, { total: 51, more: true, startAt: 25 }))
      .mockResolvedValueOnce(page(1, { total: 51, more: false, startAt: 50 }));

    await filesHandler({ operation: 'search', query: 'manual', maxResults: 60 });

    const froms = callGraphAPI.mock.calls.map(c => c[3].requests[0].from);
    expect(froms).toEqual([0, 25, 50]);
  });

  it('says so when more matches exist than were shown', async () => {
    callGraphAPI.mockResolvedValueOnce(page(20, { total: 51, more: true, startAt: 0 }));

    const result = await filesHandler({
      operation: 'search', query: 'manual', maxResults: 20
    });
    const text = result.content[0].text;

    expect(text).toContain('Showing 20 of 51');
    expect(text).toContain('TRUNCATED');
  });
});

describe('files_map_sharepoint_path existence checking (#36)', () => {
  beforeEach(() => {
    jest.clearAllMocks();
    ensureAuthenticated.mockResolvedValue('mock-access-token');
  });

  it('does not report success for a path that does not exist', async () => {
    const result = await mapHandler({
      webUrl: 'https://example.sharepoint.com/sites/Operations/Shared%20Documents/20025%20Danone%20Minster/Manuals/x.pdf'
    });
    const text = result.content[0].text;

    expect(text).not.toContain('mapped successfully');
    expect(text).toContain('could NOT be mapped');
    expect(text).toContain('[not found]');
    expect(text).toMatch(/Do not read the paths below/);
  });

  it('points the caller at the Graph API instead of a fabricated path', async () => {
    const result = await mapHandler({
      webUrl: 'https://example.sharepoint.com/sites/Operations/Shared%20Documents/Manuals/x.pdf'
    });
    expect(result.content[0].text).toContain('operation: "download"');
  });

  it('reports a verified path when the mapped directory really exists', async () => {
    const os = require('os');
    const fs = require('fs');
    const nodePath = require('path');

    const root = fs.mkdtempSync(nodePath.join(os.tmpdir(), 'sp-map-'));
    // The transform turns site "Operations" into "Operations - Documents".
    const mapped = nodePath.join(root, 'Operations - Documents');
    fs.mkdirSync(mapped, { recursive: true });

    const previous = config.SHAREPOINT_SYMLINK_PATH;
    config.SHAREPOINT_SYMLINK_PATH = root;
    try {
      const result = await mapHandler({
        webUrl: 'https://example.sharepoint.com/sites/Operations/Shared%20Documents/'
      });
      const text = result.content[0].text;
      expect(text).toContain('[verified]');
      expect(text).toContain('mapped to an existing local path');
      expect(text).not.toContain('could NOT be mapped');
    } finally {
      config.SHAREPOINT_SYMLINK_PATH = previous;
      fs.rmSync(root, { recursive: true, force: true });
    }
  });
});

describe('files tool schema (#35)', () => {
  const { filesTools } = require('../files');

  test('rejects unknown properties instead of silently ignoring them', () => {
    const schema = filesTools.find(t => t.name === 'files').inputSchema;
    expect(schema.additionalProperties).toBe(false);
  });

  test('still accepts the parameters the operations actually take', () => {
    // The guard is only safe if the real parameter names are all declared --
    // otherwise it converts a silent wrong answer into a hard failure on valid
    // calls, which is a different bug, not a fix.
    const schema = filesTools.find(t => t.name === 'files').inputSchema;
    for (const key of ['operation', 'driveId', 'folderId', 'fileId', 'path',
                       'query', 'searchScope', 'fileTypes', 'maxResults',
                       'siteId', 'destinationId', 'newName', 'name']) {
      expect(schema.properties).toHaveProperty(key);
    }
  });
});
