/**
 * The house deliverable guard on office-mcp's outward paths (owner 2026-12-07, HOUSE-DELIVERABLES-ONLY-THROUGH-
 * GOVERNING-COMMAND-20261207; the bep-bypass audit's gap 1: mail sent after a send_guard confirm, and a direct files
 * upload, could carry other bytes than the ones checked).
 *
 * office-mcp decides the exact bytes it is about to send with the monorepo's own checker, run through
 * deliverables/outward_check.py (which loads house_standards/deliverable_provenance.py and send_guard.py by path:
 * nothing is copied here). A refusal stops the call before any Graph write.
 */

const { spawn } = require('child_process');
const fs = require('fs');
const path = require('path');

const RULING_ID = 'HOUSE-DELIVERABLES-ONLY-THROUGH-GOVERNING-COMMAND-20261207';
const DELIVERABLE_GUARD_RULE = (
  `deliverables/guard.DELIVERABLE_GUARD_RULE (${RULING_ID}; owner 2026-12-07): before mail send, reply and send_draft `
  + 'transmit and before a files upload, office-mcp decides the exact bytes it is about to send with the monorepo\'s '
  + 'house_standards.deliverable_provenance check_documents, every kind gate on every document (its OUTWARD_RULE), '
  + 'loaded by path through deliverables/outward_check.py: each local attachment read once, sent from that buffer and '
  + 'checked by its real path (so a /control-narrative bundle\'s receipts resolve); a reply with attachments as Graph '
  + 'holds its draft, inline attachments carried over from the thread included (none may be a house deliverable); a '
  + 'send_draft\'s attachments as Graph holds them, its version read again before the send (a draft carrying a house '
  + 'deliverable is refused: no token binds a draft\'s body); an upload\'s content under its fileName, its target '
  + 'refused when parentPath carries a query, fragment or /content. A link (reference) attachment is decided by its '
  + 'name; an attached Outlook item is refused. Any refusal stops the call by name before the transmit (a reply draft '
  + 'refused is deleted). Mail with a house-numbered attachment of its own needs its send_guard confirm token '
  + '(sendGuardConfirm), whose preview receipt must record exactly these attachment names and sha256 and every '
  + 'recipient, and recompute to that token from this body; mail with no attachment is not checked, and mail whose '
  + 'attachments the checker finds unnumbered needs no token. A checker that is absent, fails or does not answer in '
  + 'time refuses (fail closed)');
const GATE_UNAVAILABLE = 'OFFICE_DELIVERABLE_GATE_UNAVAILABLE';
const REFUSED = 'OFFICE_DELIVERABLE_GUARD_REFUSED';
const CHECK_TIMEOUT_MS = 120000;
const SHIM = path.join(__dirname, 'outward_check.py');

const CHECKER_REL = path.join('libs', 'engineering-utils', 'src', 'engineering_utils', 'house_standards',
  'deliverable_provenance.py');
const ROOT_RESOLUTION_RULE = 'MONOREPO_ROOT_RESOLUTION_RULE: the checker\'s monorepo is OFFICE_MCP_PURANOS_ROOT when set; '
  + 'otherwise the first of the started script\'s own path (<monorepo>/servers/office-mcp/index.js, as launched, '
  + 'before symlink resolution) and this module\'s real path that holds the checker; with none, the module path, '
  + 'which the shim refuses by name (fail closed)';

/** The monorepo checkout holding the checker (ROOT_RESOLUTION_RULE). A persona starts this server through the
 * monorepo's servers/office-mcp symlink, and node resolves the module's __dirname through it, so the launched
 * path is tried first. */
function monorepoRoot() {
  if (process.env.OFFICE_MCP_PURANOS_ROOT) return process.env.OFFICE_MCP_PURANOS_ROOT;
  const candidates = [];
  if (process.argv[1]) candidates.push(path.resolve(path.dirname(path.resolve(process.argv[1])), '..', '..'));
  candidates.push(path.resolve(__dirname, '..', '..', '..'));
  return candidates.find(root => fs.existsSync(path.join(root, CHECKER_REL))) || candidates[candidates.length - 1];
}

function runShim(request) {
  const python = process.env.OFFICE_MCP_PYTHON || 'python3';
  return new Promise(resolve => {
    let child;
    try {
      child = spawn(python, ['-I', SHIM, monorepoRoot()], { stdio: ['pipe', 'pipe', 'pipe'], env: process.env });
    } catch (error) {
      resolve({ ok: false, refusals: [`${GATE_UNAVAILABLE}: ${python} could not start: ${error.message}`] });
      return;
    }
    let stdout = '';
    let stderr = '';
    let settled = false;
    const finish = verdict => {
      if (settled) return;
      settled = true;
      clearTimeout(timer);
      resolve(verdict);
    };
    const timer = setTimeout(() => {
      child.kill('SIGKILL');
      finish({ ok: false, refusals: [`${GATE_UNAVAILABLE}: the deliverable check did not answer in ${CHECK_TIMEOUT_MS / 1000} s`] });
    }, CHECK_TIMEOUT_MS);
    child.stdout.on('data', chunk => { stdout += chunk; });
    child.stderr.on('data', chunk => { stderr += chunk; });
    child.on('error', error => finish({ ok: false, refusals: [`${GATE_UNAVAILABLE}: ${python}: ${error.message}`] }));
    child.on('close', code => {
      let verdict = null;
      try {
        verdict = JSON.parse(stdout.trim().split('\n').pop() || 'null');
      } catch (error) {
        verdict = null;
      }
      if (!verdict || typeof verdict !== 'object' || typeof verdict.ok !== 'boolean'
          || (verdict.ok && code !== 0) || (!verdict.ok && !Array.isArray(verdict.refusals))) {
        finish({ ok: false, refusals: [`${GATE_UNAVAILABLE}: the deliverable check exited ${code} without a verdict`
          + (stderr.trim() ? ` (${stderr.trim().slice(-300)})` : '')] });
        return;
      }
      finish(verdict);
    });
    child.stdin.on('error', () => {});   // a child that exits early: its close event carries the verdict
    child.stdin.end(JSON.stringify(request));
  });
}

/**
 * DELIVERABLE_GUARD_RULE. ``documents``: [{ name, data: Buffer }] -- the bytes about to be sent, under the name they
 * leave with. ``recipients``: the addresses the mail reaches (mail only; a function is called only when there are
 * documents). ``body``: the body office-mcp sends (send, reply), null when it does not hold it (send_draft).
 * Returns null (go on) or the refusal text; nothing is checked, and nothing is refused, without a document.
 */
async function deliverableRefusal({ channel, operation, documents, confirm = null, body = null, recipients = [],
  purpose = null }) {
  if (!Array.isArray(documents) || documents.length === 0) return null;
  let reached = recipients;
  try {
    // only a token check reads the recipients (a reply's are Graph reads): none is made without a token
    if (typeof recipients === 'function') reached = confirm ? await recipients() : [];
  } catch (error) {
    return `${REFUSED} (${channel} ${operation}): ${GATE_UNAVAILABLE}: the recipients could not be read `
      + `(${error.message}); nothing was sent`;
  }
  if (confirm !== null && confirm !== undefined && typeof confirm !== 'string') {
    return `${REFUSED} (${channel} ${operation}): sendGuardConfirm must be the send_guard token string; nothing was sent`;
  }
  const request = {
    channel,
    operation,
    purpose: purpose || 'issue',
    confirm: confirm || null,
    body: typeof body === 'string' ? body : null,
    recipients: (reached || []).flat(Infinity).filter(Boolean).map(r => (typeof r === 'string' ? r
      : r && r.emailAddress ? r.emailAddress.address : null)).filter(Boolean),
    documents: documents.map(doc => (doc.reference ? { name: doc.name, reference: true } : {
      name: doc.name,
      b64: Buffer.from(doc.data).toString('base64'),
      ...(doc.path ? { path: doc.path } : {}),
      ...(doc.inherited ? { inherited: true } : {})
    }))
  };
  const verdict = await runShim(request);
  if (verdict.ok) return null;
  const refusals = (verdict.refusals || []).filter(Boolean);
  return `${REFUSED} (${channel} ${operation}): ${refusals.join('; ') || GATE_UNAVAILABLE}; nothing was ${channel === 'files' ? 'uploaded' : 'sent'} `
    + `(${RULING_ID})`;
}

module.exports = { DELIVERABLE_GUARD_RULE, ROOT_RESOLUTION_RULE, GATE_UNAVAILABLE, REFUSED, RULING_ID, deliverableRefusal, monorepoRoot };
