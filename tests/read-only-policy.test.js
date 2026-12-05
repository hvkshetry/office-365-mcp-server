const { describe, expect, it, afterEach } = require('@jest/globals');

// policy.READ_ONLY_RULE: OFFICE_MCP_READ_ONLY admits only READ_ONLY_TOOL_MANIFEST's operations.
function load(flag) {
  jest.resetModules();
  delete process.env.LEGAL_AGENT_DRAFT_ONLY;
  delete process.env.OFFICE_MCP_BLOCK_OWNER_IDENTITY;
  delete process.env.COMMUNICATION_AGENT_POLICY_JSON;
  delete process.env.COMMUNICATION_AGENT_AUDIT_URL;
  if (flag === undefined) delete process.env.OFFICE_MCP_READ_ONLY;
  else process.env.OFFICE_MCP_READ_ONLY = flag;
  return require('../policy');
}

afterEach(() => { delete process.env.OFFICE_MCP_READ_ONLY; });

describe('read-only office deployment', () => {
  it.each([
    ['mail', { operation: 'search', query: 'SEL' }],
    ['mail', { operation: 'read', id: 'x' }],
    ['mail', { operation: 'get_attachment', id: 'x' }],
    ['files', { operation: 'search', query: 'layout' }],
    ['files', { operation: 'download', itemId: 'x' }],
    ['files', { operation: 'cleanup_download', path: 'x' }],
    ['files_map_sharepoint_path', { webUrl: 'https://example.sharepoint.com/x' }],
    ['search', { query: 'as-built' }],
    ['teams_chat', { chatId: 'c', messageId: 'm' }],
  ])('admits the read %s %j', async (tool, args) => {
    const policy = load('1');
    expect(await policy.enforceOfficeToolPolicy(tool, args)).toBeNull();
  });

  it.each([
    ['mail', { operation: 'send', to: 'a@example.com' }],
    ['mail', { operation: 'draft', to: 'a@example.com' }],
    ['mail', { operation: 'move', id: 'x' }],
    ['mail', { operation: 'create_rule' }],
    ['mail', {}],
    ['mail', { operation: ['search'] }],
    ['files', { operation: 'upload', path: '/tmp/x' }],
    ['files', { operation: 'delete', itemId: 'x' }],
    ['calendar', { operation: 'create' }],
    ['teams_chat', { chatId: 'c', content: 'hello' }],
    ['teams_channel', { operation: 'create_message' }],
    ['system', { operation: 'authenticate' }],
    ['unknown_tool', { operation: 'list' }],
  ])('refuses the write %s %j', async (tool, args) => {
    const policy = load('true');
    const refusal = await policy.enforceOfficeToolPolicy(tool, args);
    expect(refusal).toMatch(/^OFFICE_READ_ONLY: /);
  });

  it.each([undefined, '', '0', 'no'])('leaves a deployment without the switch (%p) as it was', async (flag) => {
    const policy = load(flag);
    expect(policy.isReadOnly()).toBe(false);
    expect(await policy.enforceOfficeToolPolicy('mail', { operation: 'draft' })).toBeNull();
  });
});
