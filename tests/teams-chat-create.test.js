const { describe, it, expect, beforeEach } = require('@jest/globals');

jest.mock('../auth', () => ({ ensureAuthenticated: jest.fn().mockResolvedValue('token') }));
jest.mock('../utils/graph-api');
jest.mock('../policy', () => ({ enforceTeamsPolicy: jest.fn().mockResolvedValue(null) }));

const { callGraphAPI } = require('../utils/graph-api');
const handleTeamsChat = require('../teams/consolidated/teams_chat');

const ME = { id: 'me-id', userPrincipalName: 'hersh@purposeenergy.com', mail: 'hersh@purposeenergy.com' };

beforeEach(() => {
  callGraphAPI.mockReset();
  callGraphAPI.mockImplementation(async (_t, method, path, body) => {
    if (method === 'GET' && path === 'me') return ME;  // query goes in queryParams, never the path
    if (method === 'POST' && path === 'chats') return { id: '19:new', chatType: body.chatType, topic: body.topic };
    throw new Error(`unexpected ${method} ${path}`);
  });
});

const posted = () => callGraphAPI.mock.calls.find(c => c[1] === 'POST')[3];
const binds = body => body.members.map(m => m['user@odata.bind']);

describe('teams_chat create', () => {
  it('a single member makes a real one-on-one chat that includes the caller', async () => {
    const out = await handleTeamsChat({ operation: 'create', members: ['kuno@purposeenergy.com'] });
    expect(out.content[0].text).toMatch(/Chat created successfully/);
    expect(posted().chatType).toBe('oneOnOne');
    expect(binds(posted())).toEqual([
      "https://graph.microsoft.com/v1.0/users('me-id')",
      "https://graph.microsoft.com/v1.0/users('kuno@purposeenergy.com')",
    ]);
  });

  it.each([
    ['a JSON-array string', '["kuno@purposeenergy.com"]'],
    ['a plain string', 'kuno@purposeenergy.com'],
  ])('accepts members as %s (clients without a declared array type send strings)', async (_label, members) => {
    await handleTeamsChat({ operation: 'create', members });
    expect(posted().chatType).toBe('oneOnOne');
    expect(binds(posted())).toHaveLength(2);
  });

  it('two or more members make a group chat with its topic', async () => {
    await handleTeamsChat({ operation: 'create', members: 'a@x.com, b@x.com', topic: 'Lab data' });
    expect(posted().chatType).toBe('group');
    expect(posted().topic).toBe('Lab data');
    expect(binds(posted())).toHaveLength(2);
  });

  it('naming only yourself does not duplicate you', async () => {
    await handleTeamsChat({ operation: 'create', members: ['hersh@purposeenergy.com'] });
    expect(binds(posted())).toEqual(["https://graph.microsoft.com/v1.0/users('hersh@purposeenergy.com')"]);
  });

  it('still refuses when no members are given', async () => {
    const out = await handleTeamsChat({ operation: 'create', members: '' });
    expect(out.content[0].text).toMatch(/Missing required parameter: members/);
    expect(callGraphAPI).not.toHaveBeenCalled();
  });
});
