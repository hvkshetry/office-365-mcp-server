/**
 * deliverables/guard.DELIVERABLE_GUARD_RULE (HOUSE-DELIVERABLES-ONLY-THROUGH-GOVERNING-COMMAND-20261207): mail send,
 * reply and send_draft and files upload decide the exact bytes they send with the monorepo's deliverable check, and a
 * mail carrying a house-numbered deliverable needs the send_guard confirm token whose preview receipt binds those bytes.
 *
 * Two monorepo roots: the real checkout (the landed deliverable_provenance, on a numbered file with no build receipt
 * and on a plain file), and a fixture root holding the real send_guard.py and control gate beside a provenance stub that
 * passes a numbered file as receipted, so the token is made by send_guard's own `preview` and checked as sent. Graph
 * is mocked: nothing is sent.
 */
const fs = require('fs');
const os = require('os');
const path = require('path');
const { spawnSync } = require('child_process');
const { afterAll, afterEach, beforeAll, describe, expect, it } = require('@jest/globals');

const REAL_ROOT = process.env.OFFICE_MCP_TEST_PURANOS_ROOT || path.resolve(__dirname, '..', '..', '..');
const PROVENANCE = 'libs/engineering-utils/src/engineering_utils/house_standards/deliverable_provenance.py';
const CONTROL_GATE = 'libs/engineering-utils/src/engineering_utils/house_standards/control_document_gate.py';
const SEND_GUARD = 'skills/whatsapp-send/scripts/send_guard.py';
const HAS_REAL = [PROVENANCE, CONTROL_GATE, SEND_GUARD].every(rel => fs.existsSync(path.join(REAL_ROOT, rel)));

const STUB = `from pathlib import Path
def check_documents(documents, *, purpose="review", root_sha256=None, bep_run_id=None, bundles=(), project_ref=None,
                    every_kind=False, artifacts=None):
    results, refusals = [], []
    for doc in documents:
        path, data = doc[0], doc[1]
        name = doc[2] if len(doc) > 2 else Path(path).name
        ids = ["PR/CH2O/PR/1007"] if "CH2O" in name else []
        if b"UNRECEIPTED" in data:
            refusals.append(f"DELIVERABLE_NOT_THROUGH_GOVERNING_COMMAND: {name} declares {ids} and carries no build receipt")
            results.append({"file": str(path), "status": "refused", "identities": ids})
        else:
            results.append({"file": str(path), "status": "pass" if ids else "not_numbered", "identities": ids,
                            "receipt": "stub" if ids else None})
    return {"documents": results, "refusals": refusals}
def outward_refusals(documents, *, purpose="review", bundles=(), project_ref=None):
    return check_documents(list(documents))["refusals"]
`;

const OWNER = 'owner@example.org';
const CLIENT = 'client@example.org';
const BODY = '<p>The heat and mass balance, as built.</p>';
const DELIVERABLE = 'PR-CH2O-PR-1007-heat-and-mass-balance.txt';

let tmp;
let fixtureRoot;
let stateDir;

function write(rel, data) {
  const file = path.join(tmp, rel);
  fs.mkdirSync(path.dirname(file), { recursive: true });
  fs.writeFileSync(file, data);
  return file;
}

// send_guard's own preview: the token and the receipt it keeps (SEND_GUARD_STATE_DIR).
function preview({ to, body, attachments }) {
  const bodyFile = write(`body-${Date.now()}-${Math.random()}.html`, body);
  const args = [path.join(fixtureRoot, SEND_GUARD), 'preview', ...to.flatMap(a => ['--to', a]), '--text-file', bodyFile,
    ...attachments.flatMap(a => ['--attachment', a]), '--no-project-rulings'];
  const run = spawnSync('python3', ['-I', ...args], { env: { ...process.env, SEND_GUARD_STATE_DIR: stateDir }, encoding: 'utf8' });
  if (run.status !== 0) throw new Error(`preview failed: ${run.stderr}`);
  return JSON.parse(run.stdout).confirm;
}

beforeAll(() => {
  tmp = fs.mkdtempSync(path.join(os.tmpdir(), 'omcp-deliverable-guard-'));
  stateDir = path.join(tmp, 'send-guards');
  fixtureRoot = path.join(tmp, 'monorepo');
  if (!HAS_REAL) return;
  for (const [rel, data] of [[PROVENANCE, STUB], [CONTROL_GATE, fs.readFileSync(path.join(REAL_ROOT, CONTROL_GATE))],
    [SEND_GUARD, fs.readFileSync(path.join(REAL_ROOT, SEND_GUARD))]]) {
    fs.mkdirSync(path.dirname(path.join(fixtureRoot, rel)), { recursive: true });
    fs.writeFileSync(path.join(fixtureRoot, rel), data);
  }
});

afterAll(() => fs.rmSync(tmp, { recursive: true, force: true }));

afterEach(() => {
  delete process.env.OFFICE_MCP_PURANOS_ROOT;
  delete process.env.OFFICE_MCP_PYTHON;
  delete process.env.SEND_GUARD_STATE_DIR;
  jest.dontMock('../auth');
  jest.dontMock('../utils/graph-api');
  jest.dontMock('../policy');
  jest.resetModules();
});

function load(root, graph = {}) {
  jest.resetModules();
  process.env.OFFICE_MCP_PURANOS_ROOT = root;
  process.env.SEND_GUARD_STATE_DIR = stateDir;
  const callGraphAPI = jest.fn(async (token, method, endpoint) => {
    if (graph[`${method} ${endpoint}`]) return graph[`${method} ${endpoint}`];
    if (method === 'POST' && /\/createReply(All)?$/.test(endpoint)) return { id: 'reply-draft-1' };
    return { id: 'uploaded-1', name: 'x', size: 10 };
  });
  jest.doMock('../auth', () => ({ ensureAuthenticated: jest.fn().mockResolvedValue('access-token') }));
  jest.doMock('../utils/graph-api', () => ({ callGraphAPI }));
  jest.doMock('../policy', () => ({
    enforceMailPolicy: jest.fn().mockResolvedValue(null),
    recipientGateRefusal: jest.fn().mockResolvedValue(null),
    getExecutionPolicy: jest.fn().mockReturnValue(null),
    recordSideEffect: jest.fn().mockResolvedValue(undefined)
  }));
  const { emailTools } = require('../email');
  const { filesTools } = require('../files');
  const text = result => result.content[0].text;
  return {
    callGraphAPI,
    mail: async args => text(await emailTools[0].handler(args)),
    files: async args => text(await filesTools[0].handler(args)),
    transmits: () => callGraphAPI.mock.calls.filter(([, m, e]) => (m === 'POST' && /\/(sendMail|send)$/.test(e)) || m === 'PUT')
  };
}

const sendArgs = (extra = {}) => ({ operation: 'send', to: [CLIENT], cc: [OWNER], subject: 'HMB', body: BODY, ...extra });
const describeReal = HAS_REAL ? describe : describe.skip;

describeReal('the real house checker on the bytes sent', () => {
  it('refuses a numbered file without its build receipt on mail and upload, naming its governing command', async () => {
    const numbered = write('real/PR-CH2O-PR-1007-heat-and-mass-balance.txt', 'Heat and mass balance\n');
    const office = load(REAL_ROOT);
    const mailed = await office.mail(sendArgs({ attachments: [numbered] }));
    expect(mailed).toMatch(/^OFFICE_DELIVERABLE_GUARD_REFUSED \(mail send\): DELIVERABLE_NOT_THROUGH_GOVERNING_COMMAND/);
    expect(mailed).toContain('/sizing-to-balance');
    const uploaded = await office.files({ operation: 'upload', fileName: path.basename(numbered),
      contentBase64: fs.readFileSync(numbered).toString('base64'), driveId: 'drive-1' });
    expect(uploaded).toMatch(/^OFFICE_DELIVERABLE_GUARD_REFUSED \(files upload\): DELIVERABLE_NOT_THROUGH_GOVERNING_COMMAND/);
    // the name it is filed under declares too: plain bytes uploaded as a numbered file are refused
    const renamed = await office.files({ operation: 'upload', fileName: 'PR-CH2O-PR-1007-hmb.txt', content: 'plain\n' });
    expect(renamed).toMatch(/DELIVERABLE_NOT_THROUGH_GOVERNING_COMMAND/);
    expect(office.transmits()).toHaveLength(0);
  });

  it('leaves unnumbered attachments and uploads alone: no token asked, the same bytes go', async () => {
    const plain = write('real/site-notes.txt', 'notes from the site visit\n');
    const office = load(REAL_ROOT);
    expect(await office.mail(sendArgs({ attachments: [plain] }))).toMatch(/^Email sent successfully with 1 attachment/);
    expect(await office.files({ operation: 'upload', fileName: 'notes.txt', content: 'ünïcode notes\n' }))
      .toMatch(/^File uploaded successfully/);
    const [sendCall, putCall] = office.transmits();
    expect(sendCall[3].message.attachments[0].contentBytes).toBe(fs.readFileSync(plain).toString('base64'));
    expect(Buffer.isBuffer(putCall[3]) && putCall[3].toString('utf8')).toBe('ünïcode notes\n');
  });
});

describe('fail closed and no-attachment mail', () => {
  it('sends mail with no attachment without running the checker', async () => {
    const office = load(path.join(tmp, 'nowhere'));
    process.env.OFFICE_MCP_PYTHON = path.join(tmp, 'no-such-python');
    expect(await office.mail(sendArgs())).toBe('Email sent successfully!');
  });

  it('refuses an attachment send when the checker is absent or cannot start', async () => {
    const plain = write('absent/notes.txt', 'notes\n');
    let office = load(path.join(tmp, 'nowhere'));
    expect(await office.mail(sendArgs({ attachments: [plain] }))).toMatch(/OFFICE_DELIVERABLE_GATE_UNAVAILABLE: .*deliverable_provenance\.py is not in/);
    office = load(REAL_ROOT);
    process.env.OFFICE_MCP_PYTHON = path.join(tmp, 'no-such-python');
    expect(await office.mail(sendArgs({ attachments: [plain] }))).toMatch(/OFFICE_DELIVERABLE_GATE_UNAVAILABLE/);
    expect(office.transmits()).toHaveLength(0);
  });
});

describeReal('a deliverable mail and its send_guard token', () => {
  it('sends with the token its preview made, and refuses without it, after its bytes moved, to an unpreviewed recipient or with another body', async () => {
    const file = write(`token/${DELIVERABLE}`, 'balance, as built\n');
    const confirm = preview({ to: [CLIENT, OWNER], body: BODY, attachments: [file] });
    const office = load(fixtureRoot);
    expect(await office.mail(sendArgs({ attachments: [file] }))).toMatch(/OFFICE_SEND_GUARD_CONFIRM_REQUIRED: .*PR-CH2O-PR-1007/);
    expect(await office.mail(sendArgs({ attachments: [file], sendGuardConfirm: 'ffffffffffff' })))
      .toMatch(/OFFICE_SEND_GUARD_RECEIPT_MISSING/);
    expect(await office.mail(sendArgs({ attachments: [file], bcc: ['other@example.org'], sendGuardConfirm: confirm })))
      .toMatch(/OFFICE_SEND_GUARD_RECIPIENT_NOT_PREVIEWED: other@example.org/);
    expect(await office.mail(sendArgs({ attachments: [file], body: `${BODY}<p>one more line</p>`, sendGuardConfirm: confirm })))
      .toMatch(/OFFICE_SEND_GUARD_TOKEN_MISMATCH/);
    expect(office.transmits()).toHaveLength(0);
    expect(await office.mail(sendArgs({ attachments: [file], sendGuardConfirm: confirm }))).toMatch(/^Email sent successfully/);
    expect(office.transmits()[0][3].message.attachments[0].contentBytes).toBe(fs.readFileSync(file).toString('base64'));
    fs.writeFileSync(file, 'balance, edited after the preview\n');
    expect(await office.mail(sendArgs({ attachments: [file], sendGuardConfirm: confirm })))
      .toMatch(/SEND_CONTENT_MOVED_SINCE_PREVIEW: attachment changed after the preview: PR-CH2O-PR-1007/);
    expect(office.transmits()).toHaveLength(1);
  });

  it('a reply reaches only previewed recipients, and a draft goes only with the bytes Graph holds as previewed', async () => {
    const file = write(`draft/${DELIVERABLE}`, 'balance for the draft\n');
    const confirm = preview({ to: [CLIENT, OWNER], body: BODY, attachments: [file] });
    const bytes = fs.readFileSync(file).toString('base64');
    const draftAttachments = contentBytes => ({ value: [{ '@odata.type': '#microsoft.graph.fileAttachment', id: 'att-1', name: DELIVERABLE, contentBytes }] });
    const thread = { from: { emailAddress: { address: CLIENT } }, sender: { emailAddress: { address: CLIENT } },
      replyTo: [], toRecipients: [{ emailAddress: { address: 'me@example.org' } }], ccRecipients: [{ emailAddress: { address: OWNER } }] };
    const recipients = { toRecipients: [{ emailAddress: { address: CLIENT } }], ccRecipients: [], bccRecipients: [] };
    let office = load(fixtureRoot, {
      'GET me/messages/msg-1': thread, 'GET me': { mail: 'me@example.org' },
      'GET me/messages/draft-1/attachments': draftAttachments(bytes), 'GET me/messages/draft-1': recipients,
      'GET me/messages/draft-2/attachments': draftAttachments(Buffer.from('other bytes\n').toString('base64')),
      'GET me/messages/draft-2': recipients,
      'GET me/messages/draft-3/attachments': { value: [{ '@odata.type': '#microsoft.graph.referenceAttachment', id: 'att-9', name: 'link.docx' }] }
    });
    expect(await office.mail({ operation: 'reply', emailId: 'msg-1', replyAll: true, body: BODY, attachments: [file], sendGuardConfirm: confirm }))
      .toMatch(/^Reply sent successfully with 1 attachment/);
    expect(await office.mail({ operation: 'send_draft', draftId: 'draft-1', sendGuardConfirm: confirm })).toMatch(/^Draft sent successfully/);
    expect(await office.mail({ operation: 'send_draft', draftId: 'draft-2', sendGuardConfirm: confirm }))
      .toMatch(/SEND_CONTENT_MOVED_SINCE_PREVIEW/);
    expect(await office.mail({ operation: 'send_draft', draftId: 'draft-3' })).toMatch(/^OFFICE_DRAFT_ATTACHMENT_UNVERIFIABLE: link.docx/);
    expect(office.transmits().map(([, , e]) => e)).toEqual(['me/messages/reply-draft-1/send', 'me/messages/draft-1/send']);
  });
});
