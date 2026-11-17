const { describe, it, expect, beforeEach } = require('@jest/globals');
const teamsTools = require('../teams');
const { ensureAuthenticated } = require('../auth');
const { callGraphAPI } = require('../utils/graph-api');

jest.mock('../auth', () => ({ ensureAuthenticated: jest.fn() }));
jest.mock('../utils/graph-api');

const chat = teamsTools.find(tool => tool.name === 'teams_chat');
const run = args => chat.handler(args).then(result => result.content[0].text);
const msg = (id, iso, text = 'hello') => ({
  id, createdDateTime: iso, from: { user: { displayName: 'Abhisek' } }, body: { content: text }, attachments: []
});

describe('teams_chat list_messages paging', () => {
  beforeEach(() => {
    jest.clearAllMocks();
    ensureAuthenticated.mockResolvedValue('token');
  });

  it('follows @odata.nextLink to reach older messages', async () => {
    callGraphAPI
      .mockResolvedValueOnce({ value: [msg('3', '2026-11-17T12:00:00Z')], '@odata.nextLink': 'https://graph.microsoft.com/next1' })
      .mockResolvedValueOnce({ value: [msg('2', '2026-11-06T12:00:00Z'), msg('1', '2026-11-01T12:00:00Z')] });
    const text = await run({ operation: 'list_messages', chatId: 'c1', maxResults: 10 });
    expect(callGraphAPI).toHaveBeenCalledTimes(2);
    expect(callGraphAPI.mock.calls[1][2]).toBe('https://graph.microsoft.com/next1');
    expect(text).toContain('Found 3 messages');
    expect(text).toContain('ID: 1');
    expect(text).not.toContain('More messages');
  });

  it('sends before as a createdDateTime filter and stops at after', async () => {
    callGraphAPI.mockResolvedValueOnce({
      value: [msg('5', '2026-11-07T09:00:00Z'), msg('4', '2026-11-06T09:00:00Z'), msg('3', '2026-11-04T09:00:00Z')],
      '@odata.nextLink': 'https://graph.microsoft.com/next'
    });
    const text = await run({ operation: 'list_messages', chatId: 'c1', before: '2026-11-08', after: '2026-11-05', maxResults: 50 });
    const query = callGraphAPI.mock.calls[0][4];
    expect(query.$filter).toBe('createdDateTime lt 2026-11-08T00:00:00.000Z');
    expect(query.$orderby).toBe('createdDateTime desc');
    expect(callGraphAPI).toHaveBeenCalledTimes(1);
    expect(text).toContain('Found 2 messages');
    expect(text).not.toContain('ID: 3');
  });

  it('names the before value that continues a listing cut by maxResults', async () => {
    callGraphAPI.mockResolvedValueOnce({ value: [msg('9', '2026-11-10T10:00:00Z'), msg('8', '2026-11-09T10:00:00Z')] });
    const text = await run({ operation: 'list_messages', chatId: 'c1', maxResults: 1 });
    expect(text).toContain('Found 1 messages');
    expect(text).toContain('before: "2026-11-10T10:00:00Z"');
  });

  it('refuses an unparseable date', async () => {
    const text = await run({ operation: 'list_messages', chatId: 'c1', before: 'last week' });
    expect(text).toContain('Invalid before');
    expect(callGraphAPI).not.toHaveBeenCalled();
  });
});

describe('teams_chat get_message quoted messages', () => {
  beforeEach(() => {
    jest.clearAllMocks();
    ensureAuthenticated.mockResolvedValue('token');
  });

  it('shows the id, sender and preview of a quoted message', async () => {
    callGraphAPI.mockResolvedValueOnce({
      ...msg('77', '2026-11-17T12:16:15Z', 'this is good.'),
      attachments: [{
        id: '1793990000000', contentType: 'messageReference',
        content: JSON.stringify({ messageId: '1793990000000', messagePreview: 'Please review the RFQs', messageSender: { user: { displayName: 'Abhisek Bhattacharya' } } })
      }]
    });
    const text = await run({ operation: 'get_message', chatId: 'c1', messageId: '77' });
    expect(text).toContain('Quotes message 1793990000000 from Abhisek Bhattacharya: "Please review the RFQs"');
  });
});
