/**
 * Consolidated Email module - thin router
 * Delegates to submodules: search, folders, rules, categories, attachments, focused
 */

const fs = require('fs');
const path = require('path');
const { ensureAuthenticated } = require('../auth');
const { resolveSendToken } = require('../auth/sendas-fallback');
const { callGraphAPI } = require('../utils/graph-api');
const { safeTool } = require('../utils/errors');
const { validateId } = require('../utils/validate');
const config = require('../config');
const { enforceMailPolicy, getExecutionPolicy, recipientGateRefusal, recordSideEffect, recipientRestrictionActive, partitionRecipients } = require('../policy');
const sendOnce = require('./send-once');
const { deliverableRefusal } = require('../deliverables/guard');

// Submodule imports
const { handleEmailSearch } = require('./search');
const { mailOutputSchema, withMailStructuredContent } = require('./results');
const { handleEmailMove, handleEmailFolder } = require('./folders');
const { handleEmailRules } = require('./rules');
const { handleEmailCategories } = require('./categories');
const { getFocusedInbox } = require('./focused');
const { convertSharePointUrlToLocal, downloadEmbeddedAttachment, cleanupOldAttachments } = require('./attachments');

// ============== ATTACHMENT HELPERS ==============

/**
 * Read local file paths and build Graph API fileAttachment objects.
 * Returns array of { "@odata.type": "#microsoft.graph.fileAttachment", name, contentType, contentBytes }.
 * Files must be < 3 MB each (Graph API inline attachment limit).
 */
const MIME_MAP = {
  '.pdf': 'application/pdf', '.doc': 'application/msword',
  '.docx': 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
  '.xls': 'application/vnd.ms-excel',
  '.xlsx': 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  '.pptx': 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
  '.png': 'image/png', '.jpg': 'image/jpeg', '.jpeg': 'image/jpeg', '.gif': 'image/gif',
  '.csv': 'text/csv', '.txt': 'text/plain', '.html': 'text/html',
  '.zip': 'application/zip', '.json': 'application/json', '.xml': 'application/xml',
};

function buildFileAttachments(filePaths) {
  return readFileAttachments(filePaths).map(read => read.attachment);
}

// Each file read ONCE: the Graph attachment and the bytes it carries, so the deliverable guard
// (deliverables/guard.DELIVERABLE_GUARD_RULE) decides exactly the bytes that are sent.
function readFileAttachments(filePaths) {
  if (!filePaths || !Array.isArray(filePaths) || filePaths.length === 0) return [];
  return filePaths.map(fp => {
    const resolved = path.resolve(fp);
    if (!fs.existsSync(resolved)) {
      throw new Error(`Attachment file not found: ${fp}`);
    }
    const stats = fs.statSync(resolved);
    if (stats.size > 3 * 1024 * 1024) {
      throw new Error(`Attachment too large (${(stats.size / 1024 / 1024).toFixed(1)} MB, max 3 MB): ${path.basename(resolved)}`);
    }
    const ext = path.extname(resolved).toLowerCase();
    const content = fs.readFileSync(resolved);
    return {
      name: path.basename(resolved),
      path: resolved,
      data: content,
      attachment: {
        '@odata.type': '#microsoft.graph.fileAttachment',
        name: path.basename(resolved),
        contentType: MIME_MAP[ext] || 'application/octet-stream',
        contentBytes: content.toString('base64')
      }
    };
  });
}

// The guard reads each local file by its real path too, so a /control-narrative bundle's sidecar receipts resolve.
const guardDocuments = read => read.map(({ name, data, path: filePath }) => ({ name, data, path: filePath }));

const draftVersion = draft => `${draft?.changeKey || ''}|${draft?.lastModifiedDateTime || ''}`;

// A draft as Graph holds it -- its version and its attachments, the bytes its send sends -- for the deliverable guard
// (deliverables/guard.DELIVERABLE_GUARD_RULE). A reference attachment is a link (no bytes travel) and is decided by its
// name; an item attachment (an attached Outlook item can itself carry files) is refused by name (fail closed).
async function heldDraft(accessToken, prefix, draftId) {
  const draft = await callGraphAPI(accessToken, 'GET', `${prefix}/messages/${draftId}`, null,
    { $select: 'changeKey,lastModifiedDateTime', $expand: 'attachments' });
  const documents = [];
  for (const attachment of draft?.attachments || []) {
    const kind = attachment['@odata.type'] || '';
    const name = attachment.name || attachment.id || '(unnamed attachment)';
    if (kind === '#microsoft.graph.referenceAttachment') {
      documents.push({ name, reference: true });
      continue;
    }
    if (kind !== '#microsoft.graph.fileAttachment') {
      return { refusal: `OFFICE_DRAFT_ATTACHMENT_UNVERIFIABLE: ${name} is a ${kind || 'non-file'} attachment (an attached Outlook item can carry files office-mcp cannot read) on draft ${draftId}; attach the file itself; nothing was sent` };
    }
    let contentBytes = attachment.contentBytes;
    if (typeof contentBytes !== 'string') {
      validateId(attachment.id, 'attachmentId');
      const full = await callGraphAPI(accessToken, 'GET', `${prefix}/messages/${draftId}/attachments/${attachment.id}`, null, null);
      contentBytes = full?.contentBytes;
    }
    if (typeof contentBytes !== 'string') {
      return { refusal: `OFFICE_DRAFT_ATTACHMENT_UNVERIFIABLE: Graph returned no content for ${name} on draft ${draftId}; nothing was sent` };
    }
    documents.push({ name, data: Buffer.from(contentBytes, 'base64'), inline: attachment.isInline === true });
  }
  return { version: draftVersion(draft), documents };
}

async function draftVersionNow(accessToken, prefix, draftId) {
  return draftVersion(await callGraphAPI(accessToken, 'GET', `${prefix}/messages/${draftId}`, null,
    { $select: 'changeKey,lastModifiedDateTime' }));
}

// A reply draft the guard refused is removed, so no checked-and-refused draft waits in Drafts to be sent by hand.
async function discardDraft(accessToken, prefix, draftId) {
  try {
    await callGraphAPI(accessToken, 'DELETE', `${prefix}/messages/${draftId}`, null, null);
    return `the reply draft ${draftId} was deleted`;
  } catch (error) {
    return `the reply draft ${draftId} could not be deleted (${error.message}); delete it`;
  }
}

function normalizeEmailAddress(address) {
  return String(address || '').trim().toLowerCase();
}

function recipientAddress(recipient) {
  if (!recipient) return null;
  if (typeof recipient === 'string') return recipient;
  return recipient.emailAddress?.address || recipient.address || null;
}

function recipientName(recipient) {
  if (!recipient || typeof recipient === 'string') return null;
  return recipient.emailAddress?.name || recipient.name || null;
}

function addUniqueRecipient(recipients, seenAddresses, recipient, selfAddresses = new Set()) {
  const address = recipientAddress(recipient);
  const normalized = normalizeEmailAddress(address);
  if (!normalized || selfAddresses.has(normalized) || seenAddresses.has(normalized)) {
    return;
  }

  const emailAddress = { address };
  const name = recipientName(recipient);
  if (name) {
    emailAddress.name = name;
  }

  recipients.push({ emailAddress });
  seenAddresses.add(normalized);
}

function addUniqueRecipients(recipients, seenAddresses, sourceRecipients, selfAddresses = new Set()) {
  const items = Array.isArray(sourceRecipients) ? sourceRecipients : [sourceRecipients];
  for (const recipient of items) {
    addUniqueRecipient(recipients, seenAddresses, recipient, selfAddresses);
  }
}

function recipientsFromParam(value, selfAddresses = new Set()) {
  const recipients = [];
  const seenAddresses = new Set();
  addUniqueRecipients(recipients, seenAddresses, value, selfAddresses);
  return recipients;
}

function buildReplySubject(subject) {
  const originalSubject = subject || '';
  return /^\s*re\s*:/i.test(originalSubject) ? originalSubject : `Re: ${originalSubject}`;
}

function isReplyActionRoutingError(error) {
  const graphError = error?.graphError || {};
  const details = [
    error?.message,
    graphError.code,
    graphError.message,
    graphError.innerError?.code,
    graphError.innerError?.message
  ].filter(Boolean).join(' ');

  if (!/Mailbox move in progress|Cross Server access is not allowed|ErrorMailboxMoveInProgress/i.test(details)) {
    return false;
  }

  return error?.statusCode === 503 ||
    graphError.statusCode === 503 ||
    /status\s+503/i.test(String(error?.message || ''));
}

async function getMailboxOwnerAddresses(accessToken, mailbox) {
  const addresses = new Set();
  if (mailbox && mailbox !== 'me') {
    addresses.add(normalizeEmailAddress(mailbox));
    return addresses;
  }

  try {
    const profile = await callGraphAPI(accessToken, 'GET', 'me', null, {
      $select: 'mail,userPrincipalName'
    });
    if (profile.mail) addresses.add(normalizeEmailAddress(profile.mail));
    if (profile.userPrincipalName) addresses.add(normalizeEmailAddress(profile.userPrincipalName));
  } catch (error) {
    console.error('[EMAIL] Could not resolve current mailbox owner for reply fallback:', error.message);
  }

  return addresses;
}

async function fetchReplySourceMessage(accessToken, prefix, emailId) {
  return await callGraphAPI(
    accessToken,
    'GET',
    `${prefix}/messages/${emailId}`,
    null,
    {
      $select: 'subject,from,sender,replyTo,toRecipients,ccRecipients,internetMessageId,conversationId'
    }
  );
}

function buildFallbackReplyRecipients(originalMessage, params, selfAddresses) {
  let toRecipients;
  let ccRecipients;

  if (params.to) {
    toRecipients = recipientsFromParam(params.to, selfAddresses);
  } else {
    toRecipients = [];
    const toSeen = new Set();
    addUniqueRecipient(toRecipients, toSeen, originalMessage.sender || originalMessage.from, selfAddresses);
    addUniqueRecipients(toRecipients, toSeen, originalMessage.replyTo || [], selfAddresses);
    if (params.replyAll) {
      addUniqueRecipients(toRecipients, toSeen, originalMessage.toRecipients || [], selfAddresses);
    }
  }

  if (params.cc) {
    ccRecipients = recipientsFromParam(params.cc, selfAddresses);
  } else {
    ccRecipients = [];
    if (params.replyAll) {
      const ccSeen = new Set(toRecipients.map(r => normalizeEmailAddress(r.emailAddress?.address)));
      addUniqueRecipients(ccRecipients, ccSeen, originalMessage.ccRecipients || [], selfAddresses);
    }
  }

  return { toRecipients, ccRecipients };
}

// The recipients a reply reaches, for the recipient gate (policy.js recipientGateRefusal): the original's from, sender
// and replyTo; for reply-all its To and Cc too; and any to/cc/bcc the caller adds. A union, so never fewer than Graph
// sends to; the replying mailbox is excluded, as Graph excludes it.
async function replyGateRecipients(accessToken, prefix, params) {
  const [originalMessage, selfAddresses] = await Promise.all([
    fetchReplySourceMessage(accessToken, prefix, params.emailId),
    getMailboxOwnerAddresses(accessToken, params.mailbox)
  ]);
  const reached = [originalMessage.from, originalMessage.sender, ...(originalMessage.replyTo || [])];
  if (params.replyAll) {
    reached.push(...(originalMessage.toRecipients || []), ...(originalMessage.ccRecipients || []));
  }
  for (const field of ['to', 'cc', 'bcc']) {
    if (isPassed(params[field])) reached.push(...(Array.isArray(params[field]) ? params[field] : [params[field]]));
  }
  return reached
    .map(recipientAddress)
    .filter(address => address && !selfAddresses.has(normalizeEmailAddress(address)));
}

async function createReplyViaDraftFallback(accessToken, params, prefix, fileAttachments = []) {
  console.error('[EMAIL] Reply action hit mailbox routing error; using threaded draft fallback');

  const [originalMessage, selfAddresses] = await Promise.all([
    fetchReplySourceMessage(accessToken, prefix, params.emailId),
    getMailboxOwnerAddresses(accessToken, params.mailbox)
  ]);

  const { toRecipients, ccRecipients } = buildFallbackReplyRecipients(originalMessage, params, selfAddresses);
  if (toRecipients.length === 0) {
    throw new Error('Unable to determine reply recipients for draft-send fallback');
  }

  const draftMessage = {
    subject: buildReplySubject(originalMessage.subject),
    body: {
      contentType: 'HTML',
      content: wrapHtmlBody(params.body)
    },
    toRecipients
  };

  if (ccRecipients.length > 0) {
    draftMessage.ccRecipients = ccRecipients;
  }

  if (originalMessage.internetMessageId) {
    draftMessage.internetMessageHeaders = [
      { name: 'In-Reply-To', value: originalMessage.internetMessageId },
      { name: 'References', value: originalMessage.internetMessageId }
    ];
  }

  const draft = await callGraphAPI(
    accessToken,
    'POST',
    `${prefix}/messages`,
    draftMessage,
    null
  );

  for (const attachment of fileAttachments) {
    await callGraphAPI(
      accessToken,
      'POST',
      `${prefix}/messages/${draft.id}/attachments`,
      attachment,
      null
    );
  }

  return {
    draftId: draft.id,
    conversationId: originalMessage.conversationId || null,
    attachments: fileAttachments.length
  };
}

// HOUSE-OFFICE-MCP-NO-AUTO-RETRY-ALL-MAIL-TRANSMITS-20261119: the one place a draft is sent (send_draft, a reply with
// attachments, a reply through the draft fallback). Graph's helper never retries this call on 503/504; when its
// outcome is unknown the error names the draft, so the agent can be told which draft to look for and send again.
async function sendDraftById(accessToken, prefix, draftId) {
  try {
    return await callGraphAPI(
      accessToken,
      'POST',
      `${prefix}/messages/${draftId}/send`,
      null,
      null
    );
  } catch (error) {
    if (error && error.sendUnconfirmed) {
      error.draftId = draftId;
    }
    throw error;
  }
}

// The audit details and the agent's text for a mail-transmitting call whose outcome is unknown.
function unconfirmedDetails(error) {
  if (!error || !error.sendUnconfirmed) return {};
  return {
    send_unconfirmed: true,
    status_code: error.statusCode || null,
    ...(error.draftId ? { draftId: error.draftId } : {})
  };
}

async function sendReplyViaDraftFallback(accessToken, params, prefix, fileAttachments = []) {
  const draft = await createReplyViaDraftFallback(
    accessToken,
    params,
    prefix,
    fileAttachments
  );
  await sendDraftById(accessToken, prefix, draft.draftId);
  return draft;
}

// ============== CORE EMAIL CRUD ==============

/**
 * Core email handler for list, read, send, reply, and draft operations
 */
async function handleEmail(args) {
  if (!args || typeof args !== 'object') {
    return {
      content: [{
        type: "text",
        text: "Invalid args: expected an object with 'operation' parameter"
      }]
    };
  }

  const { operation, ...params } = args;

  if (!operation) {
    return {
      content: [{
        type: "text",
        text: "Missing required parameter: operation. Valid operations are: list, read, get_attachment, cleanup_attachment, send, reply, draft_reply_all, draft, update_draft, send_draft, list_drafts"
      }]
    };
  }

  console.error(`[EMAIL] Operation: ${operation}`);

  try {
    const accessToken = await ensureAuthenticated();

    switch (operation) {
      case 'list':
        return await listEmails(accessToken, params);
      case 'read':
        return await readEmail(accessToken, params);
      case 'get_attachment':
        return await getAttachment(accessToken, params);
      case 'cleanup_attachment':
        return cleanupAttachment(params);
      case 'send':
        console.error('[EMAIL] Sending email');
        return await sendEmail(await resolveSendToken(accessToken, params), params);
      case 'reply':
        console.error('[EMAIL] Replying to email');
        return await replyToEmail(await resolveSendToken(accessToken, params), params);
      case 'draft_reply_all':
        console.error('[EMAIL] Creating reply-all draft');
        return await createReplyAllDraft(accessToken, params);
      case 'draft':
        console.error('[EMAIL] Creating draft');
        return await createDraft(accessToken, params);
      case 'update_draft':
        return await updateDraft(accessToken, params);
      case 'send_draft':
        return await sendDraft(await resolveSendToken(accessToken, params), params);
      case 'list_drafts':
        return await listDrafts(accessToken, params);
      default:
        return {
          content: [{
            type: "text",
            text: `Invalid operation: ${operation}. Valid operations are: list, read, send, reply, draft_reply_all, draft, update_draft, send_draft, list_drafts`
          }]
        };
    }
  } catch (error) {
    console.error(`Error in email ${operation}:`, error);
    console.error('Error stack:', error.stack);
    return {
      content: [{ type: "text", text: `Error in email ${operation}: ${error.message}` }]
    };
  }
}

async function listEmails(accessToken, params) {
  const { folderId, maxResults = 10, mailbox } = params;

  if (folderId) validateId(folderId, 'folderId');
  const endpoint = folderId ?
    `${config.getMailboxPrefix(mailbox)}/mailFolders/${folderId}/messages` :
    `${config.getMailboxPrefix(mailbox)}/messages`;

  const queryParams = {
    $top: maxResults,
    $select: config.EMAIL_SELECT_FIELDS,
    $orderby: 'receivedDateTime desc'
  };

  const response = await callGraphAPI(
    accessToken,
    'GET',
    endpoint,
    null,
    queryParams
  );

  if (!response.value || response.value.length === 0) {
    return {
      content: [{ type: "text", text: "No emails found." }]
    };
  }

  const emailsList = response.value.map(email => {
    const attachments = email.hasAttachments ? ' 📎' : '';
    const fromAddress = email.from?.emailAddress?.address || email.from?.address || 'Unknown sender';
    const fromName = email.from?.emailAddress?.name || email.from?.name || '';
    const fromDisplay = fromName ? `${fromName} <${fromAddress}>` : fromAddress;
    return `- ${email.subject || '(No subject)'}${attachments}\n  From: ${fromDisplay}\n  Date: ${new Date(email.receivedDateTime).toLocaleString()}\n  ID: ${email.id}\n`;
  }).join('\n');

  return {
    content: [{
      type: "text",
      text: `Found ${response.value.length} emails:\n\n${emailsList}`
    }]
  };
}

async function readEmail(accessToken, params) {
  const { emailId, mailbox } = params;

  // Clean up old attachments periodically
  try {
    cleanupOldAttachments();
  } catch (err) {
    console.error('Error during attachment cleanup:', err);
  }

  if (!emailId) {
    return {
      content: [{
        type: "text",
        text: "Missing required parameter: emailId"
      }]
    };
  }
  validateId(emailId, 'emailId');

  // Fetch metadata only — attachments listed without downloading content
  const response = await callGraphAPI(
    accessToken,
    'GET',
    `${config.getMailboxPrefix(mailbox)}/messages/${emailId}`,
    null,
    {
      $select: 'subject,from,toRecipients,ccRecipients,receivedDateTime,body,hasAttachments',
      $expand: 'attachments($select=id,name,contentType,size)'
    }
  );

  // Drafts carry no `from` and may carry no recipients yet, so every field
  // here has to tolerate being absent.
  const formatRecipient = (r) => {
    const name = r.emailAddress?.name || r.name;
    const address = r.emailAddress?.address || r.address || 'Unknown';
    return name ? `${name} <${address}>` : address;
  };

  let emailContent = `Subject: ${response.subject || '(No subject)'}\n`;
  emailContent += `From: ${response.from ? formatRecipient(response.from) : '(Draft - not yet sent)'}\n`;
  emailContent += `To: ${(response.toRecipients || []).map(formatRecipient).join(', ') || '(No recipients)'}\n`;
  if (response.ccRecipients && response.ccRecipients.length > 0) {
    emailContent += `CC: ${response.ccRecipients.map(formatRecipient).join(', ')}\n`;
  }
  emailContent += `Date: ${response.receivedDateTime ? new Date(response.receivedDateTime).toLocaleString() : '(Not sent)'}\n`;
  emailContent += `Has Attachments: ${response.hasAttachments ? 'Yes' : 'No'}\n\n`;
  emailContent += `Body:\n${renderEmailBody(response.body)}`;

  // List attachment metadata (no download — use get_attachment to download specific files)
  if (response.attachments && response.attachments.length > 0) {
    emailContent += '\n\nAttachments:\n';

    for (let i = 0; i < response.attachments.length; i++) {
      const attachment = response.attachments[i];
      const sizeKB = attachment.size ? (attachment.size / 1024).toFixed(1) : 'Unknown';
      const odataType = attachment['@odata.type'] || '';

      if (odataType === '#microsoft.graph.referenceAttachment') {
        emailContent += `${i + 1}. ${attachment.name} (SharePoint/OneDrive link - ${sizeKB} KB)\n`;
        emailContent += `   Type: ${attachment.contentType || 'Unknown'}\n`;
        emailContent += `   Attachment ID: ${attachment.id}\n`;
      } else if (odataType === '#microsoft.graph.itemAttachment') {
        emailContent += `${i + 1}. ${attachment.name} (Outlook item)\n`;
        emailContent += `   Attachment ID: ${attachment.id}\n`;
      } else {
        // fileAttachment or unknown
        emailContent += `${i + 1}. ${attachment.name} (${sizeKB} KB)\n`;
        emailContent += `   Type: ${attachment.contentType || 'Unknown'}\n`;
        emailContent += `   Attachment ID: ${attachment.id}\n`;
      }
    }

    emailContent += '\nUse mail { operation: "get_attachment", emailId: "...", attachmentId: "..." } to download a specific attachment.';
  }

  return {
    content: [{ type: "text", text: emailContent }]
  };
}

async function getAttachment(accessToken, params) {
  const { emailId, attachmentId, mailbox } = params;

  // Clean up old attachments periodically
  try {
    cleanupOldAttachments();
  } catch (err) {
    console.error('Error during attachment cleanup:', err);
  }

  if (!emailId || !attachmentId) {
    return {
      content: [{
        type: "text",
        text: "Missing required parameters: emailId and attachmentId. Read the email first to get attachment IDs."
      }]
    };
  }
  validateId(emailId, 'emailId');
  validateId(attachmentId, 'attachmentId');

  try {
    // Fetch single attachment with full content
    const attachment = await callGraphAPI(
      accessToken,
      'GET',
      `${config.getMailboxPrefix(mailbox)}/messages/${emailId}/attachments/${attachmentId}`,
      null,
      {}
    );

    const odataType = attachment['@odata.type'] || '';

    // Reference attachments (SharePoint/OneDrive links) — return URL for in-memory processing
    if (odataType === '#microsoft.graph.referenceAttachment') {
      const sourceUrl = attachment.sourceUrl || '';
      let result = `Attachment: ${attachment.name} (SharePoint/OneDrive link)\n`;
      result += `URL: ${sourceUrl}\n`;

      const localPath = convertSharePointUrlToLocal(sourceUrl);
      if (localPath) {
        result += `Local Path: ${localPath}\n`;
      }

      result += '\nThis is a cloud file link. Use files { operation: "search" } to find and download it via Graph API for in-memory processing.';
      return { content: [{ type: "text", text: result }] };
    }

    // File attachments (embedded) — download to temp
    if (odataType === '#microsoft.graph.fileAttachment') {
      const localPath = await downloadEmbeddedAttachment(attachment, emailId, accessToken);
      const sizeKB = attachment.size ? (attachment.size / 1024).toFixed(1) : 'Unknown';

      if (localPath) {
        return {
          content: [{
            type: "text",
            text: `Downloaded: ${attachment.name}\nType: ${attachment.contentType || 'Unknown'}\nSize: ${sizeKB} KB\nLocal Path: ${localPath}\n\nUse document tools (pandas, pandoc, pdftotext) to read this file.\nAfter processing, clean up with: mail { operation: "cleanup_attachment", path: "${localPath}" }`
          }]
        };
      }

      return {
        content: [{
          type: "text",
          text: `Failed to download attachment: ${attachment.name}`
        }]
      };
    }

    // Item attachments (Outlook items)
    if (odataType === '#microsoft.graph.itemAttachment') {
      let result = `Attachment: ${attachment.name} (Outlook item)\n`;
      if (attachment.item) {
        result += `Item Type: ${attachment.item['@odata.type']}\n`;
        if (attachment.item.subject) result += `Subject: ${attachment.item.subject}\n`;
        if (attachment.item.body) result += `\nContent:\n${attachment.item.body.content || '(empty)'}`;
      }
      return { content: [{ type: "text", text: result }] };
    }

    return {
      content: [{
        type: "text",
        text: `Unsupported attachment type: ${odataType}\nName: ${attachment.name}`
      }]
    };
  } catch (error) {
    console.error(`Error getting attachment:`, error);
    return {
      content: [{ type: "text", text: `Error getting attachment: ${error.message}` }]
    };
  }
}

function cleanupAttachment(params) {
  const { path: filePath } = params;

  if (!filePath) {
    return {
      content: [{ type: "text", text: "Missing required parameter: path" }]
    };
  }

  // Safety: only allow deleting files inside the temp attachments directory
  const tempDir = config.TEMP_ATTACHMENTS_PATH;
  const resolvedPath = path.resolve(filePath);
  const resolvedTempDir = path.resolve(tempDir);

  if (!resolvedPath.startsWith(resolvedTempDir + path.sep) && resolvedPath !== resolvedTempDir) {
    return {
      content: [{
        type: "text",
        text: `Security: can only clean up files in ${tempDir}. Provided path is outside the temp directory.`
      }]
    };
  }

  try {
    if (fs.existsSync(resolvedPath)) {
      fs.unlinkSync(resolvedPath);
      return {
        content: [{ type: "text", text: `Cleaned up: ${path.basename(resolvedPath)}` }]
      };
    }
    return {
      content: [{ type: "text", text: `File already removed: ${path.basename(resolvedPath)}` }]
    };
  } catch (err) {
    console.error('Error cleaning up attachment:', err);
    return {
      content: [{ type: "text", text: `Error cleaning up: ${err.message}` }]
    };
  }
}

async function sendEmail(accessToken, params) {
  try {
    const policyError = await enforceMailPolicy('send', params);
    if (policyError) {
      return {
        content: [{ type: "text", text: policyError }]
      };
    }

    if (!params || typeof params !== 'object') {
      return {
        content: [{
          type: "text",
          text: "Invalid parameters: expected an object with to, subject, and body"
        }]
      };
    }

    if (!params.to || !params.subject || !params.body) {
      return {
        content: [{
          type: "text",
          text: "Missing required parameters: to, subject, and body"
        }]
      };
    }

    const toRecipients = Array.isArray(params.to) ? params.to :
                         (typeof params.to === 'string' ? [params.to] : []);

    if (toRecipients.length === 0) {
      return {
        content: [{
          type: "text",
          text: "Invalid 'to' parameter. Please provide valid email address(es)."
        }]
      };
    }

    const gateRefusal = await recipientGateRefusal('send', [params.to, params.cc, params.bcc], params);
    if (gateRefusal) {
      return { content: [{ type: "text", text: gateRefusal }] };
    }

    const message = {
      subject: params.subject,
      body: {
        contentType: "HTML",
        content: params.body
      },
      toRecipients: toRecipients.map(email => ({
        emailAddress: { address: email }
      }))
    };

    if (params.mailbox && params.mailbox !== 'me') {
      message.from = {
        emailAddress: { address: params.mailbox }
      };
    }

    if (params.cc) {
      const ccRecipients = Array.isArray(params.cc) ? params.cc : [params.cc];
      if (ccRecipients.length > 0) {
        message.ccRecipients = ccRecipients.map(email => ({
          emailAddress: { address: email }
        }));
      }
    }

    if (params.bcc) {
      const bccRecipients = Array.isArray(params.bcc) ? params.bcc : [params.bcc];
      if (bccRecipients.length > 0) {
        message.bccRecipients = bccRecipients.map(email => ({
          emailAddress: { address: email }
        }));
      }
    }

    // Attach files if provided
    let sentFiles = [];
    if (params.attachments && params.attachments.length > 0) {
      sentFiles = readFileAttachments(params.attachments);
      message.attachments = sentFiles.map(read => read.attachment);
    }

    // deliverables/guard.DELIVERABLE_GUARD_RULE: the bytes in `message.attachments`, before any Graph call.
    const guardRefusal = await deliverableRefusal({
      channel: 'mail', operation: 'send', documents: guardDocuments(sentFiles), confirm: params.sendGuardConfirm,
      body: params.body, recipients: [params.to, params.cc, params.bcc], purpose: params.controlPurpose
    });
    if (guardRefusal) {
      return { content: [{ type: "text", text: guardRefusal }] };
    }

    // HOUSE-OFFICE-MCP-SEND-ONCE-20261119: a keyed send (policy.send_once) goes out exactly once: the sent ledger or
    // the mailbox's Sent Items already holding the key answers "already sent" and nothing is sent again.
    const once = sendOnce.sendOnceOf(typeof getExecutionPolicy === 'function' ? getExecutionPolicy() : null);
    if (once) {
      const prior = await sendOnce.alreadySent(once, config.getMailboxPrefix(params.mailbox),
        (method, endpoint, body, query) => callGraphAPI(accessToken, method, endpoint, body, query));
      if (prior.sent) {
        await recordSideEffect('mail.send', 'success', params.mailbox || null, {
          to: toRecipients, subject: params.subject, send_key: once.key, already_sent: true, witness: prior.witness,
          ...(prior.ledgerWriteError ? { ledger_write_failed: true, ledger_error: String(prior.ledgerWriteError).slice(0, 300) } : {})
        });
        return {
          content: [{ type: "text", text: `Email already sent for ${once.key} (${prior.witness}); not sent again (${sendOnce.SEND_ONCE_RULING_ID}).` }]
        };
      }
    }

    const sendEndpoint = `${config.getMailboxPrefix(params.mailbox)}/sendMail`;
    const postMessage = outgoing => callGraphAPI(
      accessToken,
      'POST',
      sendEndpoint,
      {
        message: outgoing,
        saveToSentItems: true
      },
      null
    );
    let stampRejection = null;
    let ledgerError = null;
    if (once) {
      try {
        await postMessage(sendOnce.stampSendKey(message, once.key));
      } catch (error) {
        // Only a definite request-validation refusal (HTTP 400) proves nothing went out: send once more, unstamped,
        // so the day's email is not lost to the stamp. A timeout, a 5xx or anything ambiguous is never retried here:
        // the first send may have gone out.
        if (!sendOnce.definiteStampRejection(error)) {
          throw error;
        }
        stampRejection = String(error.message || error).slice(0, 300);
        console.error(`[EMAIL] Send key stamp refused by Graph (${stampRejection}); sending once unstamped`);
        await postMessage(message);
      }
      // Graph accepted the send: a ledger that cannot be written never fails the call (Sent Items is the witness).
      ledgerError = sendOnce.recordSent(once, {
        to: toRecipients, subject: params.subject, mailbox: params.mailbox || null,
        ...(stampRejection ? { stamp_rejected: true } : {})
      });
      if (ledgerError) {
        console.error(`[EMAIL] Sent ledger not written for ${once.key}: ${ledgerError}`);
      }
    } else {
      await postMessage(message);
    }

    const attachCount = message.attachments ? message.attachments.length : 0;
    const attachMsg = attachCount > 0 ? ` with ${attachCount} attachment(s)` : '';
    await recordSideEffect('mail.send', 'success', params.mailbox || null, {
      to: toRecipients,
      subject: params.subject,
      attachments: attachCount,
      ...(once ? { send_key: once.key } : {}),
      ...(stampRejection ? { stamp_rejected: true, stamp_rejection: stampRejection } : {}),
      ...(ledgerError ? { ledger_write_failed: true, ledger_error: String(ledgerError).slice(0, 300) } : {})
    });
    return {
      content: [{ type: "text", text: `Email sent successfully${attachMsg}!` }]
    };
  } catch (error) {
    console.error('[EMAIL] Send error:', error.message);
    // HOUSE-OFFICE-MCP-NO-SENDMAIL-AUTO-RETRY-20261119: a sendMail answered 5xx, or not answered, was not retried: the
    // email may have gone out. The audit row says so, and the agent is told to check Sent Items before sending again.
    const unconfirmed = Boolean(error && error.sendUnconfirmed);
    await recordSideEffect('mail.send', 'failed', params?.mailbox || null, {
      error: error.message,
      subject: params?.subject || null,
      ...(unconfirmed ? { send_unconfirmed: true, status_code: error.statusCode || null } : {})
    });
    if (unconfirmed) {
      let keyed = null;
      try {
        keyed = sendOnce.sendOnceOf(typeof getExecutionPolicy === 'function' ? getExecutionPolicy() : null);
      } catch (policyError) {
        keyed = null;
      }
      const keyedNote = keyed
        ? `\nThis send is keyed (${keyed.key}): a repeated mail send in this dispatch asks Sent Items for that key ` +
          'first and sends nothing if the email is there, so after waiting a minute it is safe to send again.'
        : '';
      return {
        content: [{ type: "text", text: `Email send UNCONFIRMED: ${error.message}${keyedNote}` }]
      };
    }
    return {
      content: [{ type: "text", text: `Email send error: ${error.message}` }]
    };
  }
}

async function replyToEmail(accessToken, params) {
  try {
    const policyError = await enforceMailPolicy('reply', params);
    if (policyError) {
      return {
        content: [{ type: "text", text: policyError }]
      };
    }

    if (!params || typeof params !== 'object') {
      return {
        content: [{
          type: "text",
          text: "Invalid parameters: expected an object with emailId and body"
        }]
      };
    }

    if (!params.emailId || !params.body) {
      return {
        content: [{
          type: "text",
          text: "Missing required parameters: emailId and body. Use 'reply' to respond in-thread to an existing email."
        }]
      };
    }
    validateId(params.emailId, 'emailId');

    const gateRefusal = await recipientGateRefusal(
      'reply',
      () => replyGateRecipients(accessToken, config.getMailboxPrefix(params.mailbox), params),
      params
    );
    if (gateRefusal) {
      return { content: [{ type: "text", text: gateRefusal }] };
    }

    // ---- Resolve, filter, pin -------------------------------------------
    // `reply`/`replyAll` name no recipients in params: Graph expands the thread
    // server-side, so the recipient fence in enforceMailPolicy() above sees an
    // empty address list and passes. Resolve the real list here, drop anyone
    // this persona may not address, and pin the survivors explicitly with
    // replyAll turned OFF -- filtering while still calling replyAll would let
    // Graph re-expand the thread and silently undo the filter.
    let strippedRecipients = [];
    if (recipientRestrictionActive()) {
      const resolvePrefix = config.getMailboxPrefix(params.mailbox);
      const [originalMessage, selfAddresses] = await Promise.all([
        fetchReplySourceMessage(accessToken, resolvePrefix, params.emailId),
        getMailboxOwnerAddresses(accessToken, params.mailbox)
      ]);
      const resolved = buildFallbackReplyRecipients(originalMessage, params, selfAddresses);
      const to = partitionRecipients(resolved.toRecipients);
      const cc = partitionRecipients(resolved.ccRecipients);
      strippedRecipients = [...new Set([...to.removed, ...cc.removed])];

      if (to.kept.length === 0) {
        const reason = strippedRecipients.length
          ? `Blocked by communication-agent policy: every recipient on this thread is outside `
            + `this agent's allowed list (${strippedRecipients.join(', ')}). Nothing was sent.`
          : 'Blocked by communication-agent policy: no allowed reply recipient could be '
            + 'determined for this thread. Nothing was sent.';
        await recordSideEffect('mail.reply', 'blocked', params.mailbox || null, {
          reason,
          emailId: params.emailId,
          removed: strippedRecipients
        });
        return { content: [{ type: "text", text: reason }] };
      }

      params = {
        ...params,
        replyAll: false,
        to: to.kept.map(r => r.emailAddress.address),
        cc: cc.kept.length ? cc.kept.map(r => r.emailAddress.address) : undefined
      };

      if (strippedRecipients.length) {
        await recordSideEffect('mail.reply', 'stripped', params.mailbox || null, {
          emailId: params.emailId,
          removed: strippedRecipients,
          kept: [...params.to, ...(params.cc || [])]
        });
      }
    }

    // Use comment (not message.body) so Graph preserves the quoted original message.
    // message.body replaces the entire reply body, wiping the original.
    const replyPayload = {
      comment: params.body
    };

    // Only add message object if we need to override from/to/cc
    const messageOverrides = {};

    if (params.mailbox && params.mailbox !== 'me') {
      messageOverrides.from = {
        emailAddress: { address: params.mailbox }
      };
    }

    if (params.to) {
      const toRecipients = Array.isArray(params.to) ? params.to : [params.to];
      messageOverrides.toRecipients = toRecipients.map(email => ({
        emailAddress: { address: email }
      }));
    }

    if (params.cc) {
      const ccRecipients = Array.isArray(params.cc) ? params.cc : [params.cc];
      messageOverrides.ccRecipients = ccRecipients.map(email => ({
        emailAddress: { address: email }
      }));
    }

    if (Object.keys(messageOverrides).length > 0) {
      replyPayload.message = messageOverrides;
    }

    // The agent is instructed to reply-all and never drop recipients, so a
    // silent strip would train it on a false model and leave the removed party
    // waiting for an answer that is never coming. Say so in the tool result.
    const stripNotice = strippedRecipients.length
      ? ` NOTE: ${strippedRecipients.length} recipient(s) outside your allowed list were removed `
        + `before sending (${strippedRecipients.join(', ')}). They did NOT receive this reply — `
        + `say so in the thread, or ask a person to forward it.`
      : '';

    const prefix = config.getMailboxPrefix(params.mailbox);
    const sentFiles = params.attachments && params.attachments.length > 0
      ? readFileAttachments(params.attachments)
      : [];
    const fileAttachments = sentFiles.map(read => read.attachment);
    const hasAttachments = fileAttachments.length > 0;

    // deliverables/guard.DELIVERABLE_GUARD_RULE: the bytes in `fileAttachments`, before any Graph write.
    const guardRefusal = await deliverableRefusal({
      channel: 'mail', operation: 'reply', documents: guardDocuments(sentFiles), confirm: params.sendGuardConfirm,
      body: params.body, recipients: () => replyGateRecipients(accessToken, prefix, params),
      purpose: params.controlPurpose
    });
    if (guardRefusal) {
      return { content: [{ type: "text", text: guardRefusal }] };
    }

    try {
      // If attachments are provided, use createReply -> addAttachments -> send
      // because the /reply endpoint doesn't support inline attachments.
      if (hasAttachments) {
        const replyAction = params.replyAll ? 'createReplyAll' : 'createReply';
        const draft = await callGraphAPI(
          accessToken,
          'POST',
          `${prefix}/messages/${params.emailId}/${replyAction}`,
          replyPayload,
          null
        );

        for (const att of fileAttachments) {
          await callGraphAPI(
            accessToken,
            'POST',
            `${prefix}/messages/${draft.id}/attachments`,
            att,
            null
          );
        }

        // DELIVERABLE_GUARD_RULE: the reply as Graph holds it, with any inline attachment it carried over from the
        // thread (never one of ours: those go under the token; an inherited one may not be a house deliverable).
        const held = await heldDraft(accessToken, prefix, draft.id);
        const ownPaths = new Map(sentFiles.map(read => [read.name, read.path]));
        const heldRefusal = held.refusal || await deliverableRefusal({
          channel: 'mail', operation: 'reply', confirm: params.sendGuardConfirm, body: params.body,
          purpose: params.controlPurpose, recipients: () => replyGateRecipients(accessToken, prefix, params),
          documents: held.documents.map(doc => (doc.reference || doc.inline || !ownPaths.has(doc.name)
            ? { ...doc, inherited: true } : { ...doc, path: ownPaths.get(doc.name) }))
        });
        if (heldRefusal) {
          const discarded = await discardDraft(accessToken, prefix, draft.id);
          return { content: [{ type: "text", text: `${heldRefusal}; ${discarded}` }] };
        }

        await sendDraftById(accessToken, prefix, draft.id);

        await recordSideEffect('mail.reply', 'success', params.mailbox || null, {
          emailId: params.emailId,
          replyAll: !!params.replyAll,
          attachments: fileAttachments.length,
          strippedRecipients
        });
        return {
          content: [{ type: "text", text: `Reply sent successfully with ${fileAttachments.length} attachment(s)! The reply is threaded under the original email.${stripNotice}` }]
        };
      }

      const replyEndpoint = params.replyAll
        ? `${prefix}/messages/${params.emailId}/replyAll`
        : `${prefix}/messages/${params.emailId}/reply`;
      await callGraphAPI(
        accessToken,
        'POST',
        replyEndpoint,
        replyPayload,
        null
      );

      await recordSideEffect('mail.reply', 'success', params.mailbox || null, {
        emailId: params.emailId,
        replyAll: !!params.replyAll,
        attachments: 0,
        strippedRecipients
      });
      return {
        content: [{ type: "text", text: `Reply sent successfully! The reply is threaded under the original email.${stripNotice}` }]
      };
    } catch (actionError) {
      if (!isReplyActionRoutingError(actionError)) {
        throw actionError;
      }

      const fallback = await sendReplyViaDraftFallback(accessToken, params, prefix, fileAttachments);

      await recordSideEffect('mail.reply', 'success', params.mailbox || null, {
        emailId: params.emailId,
        replyAll: !!params.replyAll,
        attachments: fallback.attachments,
        fallback: 'draft-send',
        draftId: fallback.draftId,
        conversationId: fallback.conversationId
      });

      const attachMsg = fallback.attachments > 0 ? ` with ${fallback.attachments} attachment(s)` : '';
      return {
        fallback: 'draft-send',
        content: [{
          type: "text",
          text: `Reply sent successfully${attachMsg} via fallback: draft-send.${stripNotice}`
        }]
      };
    }
  } catch (error) {
    console.error('[EMAIL] Reply error:', error.message);
    await recordSideEffect('mail.reply', 'failed', params?.mailbox || null, {
      error: error.message,
      emailId: params?.emailId || null,
      ...unconfirmedDetails(error)
    });
    if (error && error.sendUnconfirmed) {
      // the reply may have gone out: the agent checks Sent Items first; a reply that was being sent as a draft is
      // finished by sending that draft, never by replying again
      const draftNote = error.draftId
        ? `\nThe reply was being sent as draft ${error.draftId}. If it is still absent from Sent Items after a ` +
          `minute and that draft is still in Drafts, send that draft (mail { operation: "send_draft", draftId: ` +
          `"${error.draftId}" }); do not reply again, which would write a second reply.`
        : '';
      return {
        content: [{ type: "text", text: `Email reply UNCONFIRMED: ${error.message}${draftNote}` }]
      };
    }
    return {
      content: [{ type: "text", text: `Email reply error: ${error.message}` }]
    };
  }
}

// draft_reply_all acts on exactly these parameters. Anything else the caller names is refused by name: the handler
// used to post only { comment } to createReplyAll, so cc (and bcc, to, subject ...) vanished without a word.
const DRAFT_REPLY_ALL_PARAMS = new Set(['emailId', 'body', 'mailbox', 'attachments', 'cc', 'bcc', 'replyAll']);

function isPassed(value) {
  if (value === undefined || value === null || value === '') return false;
  return !(Array.isArray(value) && value.length === 0);
}

function draftReplyAllRefusal(params) {
  const unsupported = Object.keys(params || {})
    .filter(key => !DRAFT_REPLY_ALL_PARAMS.has(key) && isPassed(params[key]));
  if (params?.replyAll === false) unsupported.push('replyAll=false (draft_reply_all is always reply-all)');
  if (unsupported.length === 0) return null;
  return `draft_reply_all does not support: ${unsupported.join(', ')}. Nothing was created. It takes emailId, body, `
    + 'mailbox, attachments, cc and bcc (cc/bcc are ADDED to the reply-all recipients); change To, the subject or '
    + 'remove a recipient afterwards with update_draft on the returned draftId.';
}

// Add the caller's cc/bcc to the recipients the reply-all draft already carries (never drop one: email-formatting,
// "never drop recipients"), de-duplicated case-insensitively against To, Cc and Bcc, then PATCH the draft once.
async function addReplyAllDraftRecipients(accessToken, prefix, draft, params) {
  if (!isPassed(params.cc) && !isPassed(params.bcc)) return null;
  const current = (Array.isArray(draft.toRecipients) && Array.isArray(draft.ccRecipients))
    ? draft
    : await callGraphAPI(accessToken, 'GET', `${prefix}/messages/${draft.id}`, null, {
      $select: 'toRecipients,ccRecipients,bccRecipients'
    });
  const seen = new Set([
    ...(current.toRecipients || []),
    ...(current.ccRecipients || []),
    ...(current.bccRecipients || [])
  ].map(r => normalizeEmailAddress(recipientAddress(r))));
  const update = {};
  if (isPassed(params.cc)) {
    const cc = [...(current.ccRecipients || [])];
    addUniqueRecipients(cc, seen, params.cc);
    update.ccRecipients = cc;
  }
  if (isPassed(params.bcc)) {
    const bcc = [...(current.bccRecipients || [])];
    addUniqueRecipients(bcc, seen, params.bcc);
    update.bccRecipients = bcc;
  }
  await callGraphAPI(accessToken, 'PATCH', `${prefix}/messages/${draft.id}`, update, null);
  const addresses = list => (list || []).map(recipientAddress);
  return { cc: addresses(update.ccRecipients), bcc: addresses(update.bccRecipients) };
}

async function createReplyAllDraft(accessToken, params) {
  let draft;
  try {
    const policyError = await enforceMailPolicy('draft_reply_all', params);
    if (policyError) {
      return { content: [{ type: 'text', text: policyError }] };
    }
    const refusal = draftReplyAllRefusal(params);
    if (refusal) {
      return { content: [{ type: 'text', text: refusal }] };
    }
    if (!params?.emailId || !params?.body) {
      return {
        content: [{
          type: 'text',
          text: 'Missing required parameters: emailId and body for draft_reply_all'
        }]
      };
    }
    validateId(params.emailId, 'emailId');
    const prefix = config.getMailboxPrefix(params.mailbox);
    const fileAttachments = params.attachments?.length
      ? buildFileAttachments(params.attachments)
      : [];
    let fallback = null;
    try {
      draft = await callGraphAPI(
        accessToken,
        'POST',
        `${prefix}/messages/${params.emailId}/createReplyAll`,
        { comment: params.body },
        null
      );
      for (const attachment of fileAttachments) {
        await callGraphAPI(
          accessToken,
          'POST',
          `${prefix}/messages/${draft.id}/attachments`,
          attachment,
          null
        );
      }
    } catch (actionError) {
      if (!isReplyActionRoutingError(actionError)) throw actionError;
      // The fallback derives the reply-all recipients itself; the caller's cc/bcc are added below, on either path.
      const { cc, bcc, ...derived } = params;
      const fallbackDraft = await createReplyViaDraftFallback(
        accessToken,
        { ...derived, replyAll: true },
        prefix,
        fileAttachments
      );
      draft = { id: fallbackDraft.draftId, conversationId: fallbackDraft.conversationId };
      fallback = 'threaded-draft';
    }
    let added;
    try {
      added = await addReplyAllDraftRecipients(accessToken, prefix, draft, params);
    } catch (recipientError) {
      await recordSideEffect('mail.draft_reply_all', 'failed', params.mailbox || null, {
        emailId: params.emailId,
        draftId: draft.id,
        error: `cc/bcc not applied: ${recipientError.message}`,
        sent: false
      });
      return {
        draftId: draft.id,
        sent: false,
        fallback,
        content: [{
          type: 'text',
          text: `Reply-all draft ${draft.id} was created but adding cc/bcc FAILED (${recipientError.message}); the `
            + 'draft carries only the reply-all recipients. Add them with update_draft. No message was sent.'
        }]
      };
    }
    await recordSideEffect('mail.draft_reply_all', 'success', params.mailbox || null, {
      emailId: params.emailId,
      draftId: draft.id,
      attachments: fileAttachments.length,
      cc: added ? added.cc.length : 0,
      bcc: added ? added.bcc.length : 0,
      fallback,
      sent: false
    });
    const recipientNote = added
      ? [added.cc.length ? ` Cc: ${added.cc.join(', ')}.` : '', added.bcc.length ? ` Bcc: ${added.bcc.join(', ')}.` : '']
        .join('')
      : '';
    return {
      draftId: draft.id,
      sent: false,
      fallback,
      ...(added ? { cc: added.cc, bcc: added.bcc } : {}),
      content: [{
        type: 'text',
        text: `Reply-all draft created. Draft ID: ${draft.id}.${recipientNote} No message was sent.`
      }]
    };
  } catch (error) {
    await recordSideEffect('mail.draft_reply_all', 'failed', params?.mailbox || null, {
      emailId: params?.emailId || null,
      draftId: draft?.id || null,
      error: error.message
    });
    return { content: [{ type: 'text', text: `Reply-all draft error: ${error.message}` }] };
  }
}

// ============== DRAFT EMAIL FUNCTIONS ==============

function wrapHtmlBody(bodyContent) {
  // Strip CDATA wrappers if present
  if (bodyContent.includes('<![CDATA[')) {
    bodyContent = bodyContent.replace(/<!\[CDATA\[/g, '').replace(/\]\]>/g, '');
  }

  // Ensure proper HTML structure with professional font styling
  if (!bodyContent.includes('<html>')) {
    bodyContent = `<html>
<head>
<style>
body {
  font-family: 'Segoe UI', Tahoma, Geneva, Verdana, Arial, sans-serif;
  font-size: 11pt;
  color: #333333;
}
table {
  border-collapse: collapse;
  margin: 10px 0;
}
th, td {
  border: 1px solid #ddd;
  padding: 8px;
  text-align: left;
}
th {
  background-color: #f2f2f2;
  font-weight: bold;
}
h3 {
  color: #2c3e50;
  margin-top: 15px;
  margin-bottom: 10px;
}
ul, ol {
  margin: 10px 0;
}
</style>
</head>
<body>${bodyContent}</body>
</html>`;
  } else if (!bodyContent.includes('font-family') && !bodyContent.includes('Gulim')) {
    bodyContent = bodyContent.replace('<body>', `<body style="font-family: 'Segoe UI', Tahoma, Geneva, Verdana, Arial, sans-serif; font-size: 11pt; color: #333333;">`);
  }

  // Replace any Gulim font references with professional fonts
  bodyContent = bodyContent.replace(/font-family:\s*["']?Gulim["']?[^;]*/gi, "font-family: 'Segoe UI', Tahoma, Geneva, Verdana, Arial, sans-serif");

  return bodyContent;
}

async function createDraft(accessToken, params) {
  try {
    const policyError = await enforceMailPolicy('draft', params);
    if (policyError) {
      return {
        content: [{ type: "text", text: policyError }]
      };
    }

    if (!params.subject && !params.body && !params.to) {
      return {
        content: [{
          type: "text",
          text: "At least one parameter required: subject, body, or to"
        }]
      };
    }

    const draftMessage = {};

    if (params.subject) {
      draftMessage.subject = params.subject;
    }

    if (params.body) {
      draftMessage.body = {
        contentType: "HTML",
        content: wrapHtmlBody(params.body)
      };
    }

    if (params.to) {
      const toRecipients = Array.isArray(params.to) ? params.to : [params.to];
      draftMessage.toRecipients = toRecipients.map(email => ({
        emailAddress: { address: email }
      }));
    }

    if (params.cc) {
      const ccRecipients = Array.isArray(params.cc) ? params.cc : [params.cc];
      draftMessage.ccRecipients = ccRecipients.map(email => ({
        emailAddress: { address: email }
      }));
    }

    if (params.bcc) {
      const bccRecipients = Array.isArray(params.bcc) ? params.bcc : [params.bcc];
      draftMessage.bccRecipients = bccRecipients.map(email => ({
        emailAddress: { address: email }
      }));
    }

    // Attach files if provided
    if (params.attachments && params.attachments.length > 0) {
      draftMessage.attachments = buildFileAttachments(params.attachments);
    }

    // HOUSE-OFFICE-MCP-KEYED-SEND-COVERS-SENT-DRAFT-20261120: a keyed dispatch that writes its email as a draft first.
    // The witnesses are asked before anything is written, and the draft is created carrying the key.
    const prefix = config.getMailboxPrefix(params.mailbox);
    const once = sendOnce.sendOnceOf(typeof getExecutionPolicy === 'function' ? getExecutionPolicy() : null);
    if (once) {
      const prior = await sendOnce.alreadySent(once, prefix,
        (method, endpoint, body, query) => callGraphAPI(accessToken, method, endpoint, body, query));
      if (prior.sent) {
        await recordSideEffect('mail.draft', 'success', params.mailbox || null, {
          subject: params.subject || null, send_key: once.key, already_sent: true, witness: prior.witness,
          ...(prior.ledgerWriteError ? { ledger_write_failed: true, ledger_error: String(prior.ledgerWriteError).slice(0, 300) } : {})
        });
        return {
          content: [{ type: "text", text: `Email already sent for ${once.key} (${prior.witness}); no draft was written and there is nothing to send (${sendOnce.KEYED_DRAFT_RULING_ID}).` }]
        };
      }
    }

    const writeDraft = outgoing => callGraphAPI(accessToken, 'POST', `${prefix}/messages`, outgoing, null);
    let response;
    let stampRejection = null;
    if (once) {
      try {
        response = await writeDraft(sendOnce.stampSendKey(draftMessage, once.key));
      } catch (error) {
        // only a definite refusal of the stamped draft: it is written once more, unstamped; send_draft stamps again
        if (!sendOnce.definiteStampRejection(error)) {
          throw error;
        }
        stampRejection = String(error.message || error).slice(0, 300);
        console.error(`[EMAIL] Graph refused the stamped draft for ${once.key}; writing it unstamped: ${stampRejection}`);
        response = await writeDraft(draftMessage);
      }
    } else {
      response = await writeDraft(draftMessage);
    }

    const attachCount = draftMessage.attachments ? draftMessage.attachments.length : 0;
    const attachMsg = attachCount > 0 ? `\nAttachments: ${attachCount}` : '';
    await recordSideEffect('mail.draft', 'success', params.mailbox || null, {
      draftId: response.id,
      subject: response.subject || params.subject || null,
      attachments: attachCount,
      ...(once ? { send_key: once.key } : {}),
      ...(stampRejection ? { stamp_rejected: true, stamp_rejection: stampRejection } : {})
    });
    const keyedMsg = once
      ? `\nKeyed send ${once.key}: send this draft with mail { operation: "send_draft", draftId: "${response.id}" }; it goes out once.`
      : '';
    return {
      content: [{
        type: "text",
        text: `Draft created successfully!\nDraft ID: ${response.id}\nSubject: ${response.subject || '(No subject)'}${attachMsg}${keyedMsg}`
      }]
    };
  } catch (error) {
    console.error('Error creating draft:', error);
    await recordSideEffect('mail.draft', 'failed', params?.mailbox || null, {
      error: error.message,
      subject: params?.subject || null
    });
    return {
      content: [{ type: "text", text: `Error creating draft: ${error.message}` }]
    };
  }
}

async function updateDraft(accessToken, params) {
  try {
    // update_draft was the one addressing operation that never consulted the
    // execution policy, which left a three-step hole: draft to an internal
    // address (checked), update_draft to swap in an outsider (unchecked), then
    // send_draft by id (recipients live on the draft in Exchange, so nothing
    // downstream can see them). Inert unless a policy is configured.
    const policyError = await enforceMailPolicy('update_draft', params);
    if (policyError) {
      return {
        content: [{ type: "text", text: policyError }]
      };
    }

    const { draftId, mailbox, ...updateParams } = params;

    if (!draftId) {
      return {
        content: [{
          type: "text",
          text: "Missing required parameter: draftId"
        }]
      };
    }
    validateId(draftId, 'draftId');

    const updateMessage = {};

    if (updateParams.subject) {
      updateMessage.subject = updateParams.subject;
    }

    if (updateParams.body) {
      updateMessage.body = {
        contentType: "HTML",
        content: wrapHtmlBody(updateParams.body)
      };
    }

    if (updateParams.to) {
      const toRecipients = Array.isArray(updateParams.to) ? updateParams.to : [updateParams.to];
      updateMessage.toRecipients = toRecipients.map(email => ({
        emailAddress: { address: email }
      }));
    }

    if (updateParams.cc) {
      const ccRecipients = Array.isArray(updateParams.cc) ? updateParams.cc : [updateParams.cc];
      updateMessage.ccRecipients = ccRecipients.map(email => ({
        emailAddress: { address: email }
      }));
    }

    if (updateParams.bcc) {
      const bccRecipients = Array.isArray(updateParams.bcc) ? updateParams.bcc : [updateParams.bcc];
      updateMessage.bccRecipients = bccRecipients.map(email => ({
        emailAddress: { address: email }
      }));
    }

    const prefix = config.getMailboxPrefix(mailbox);

    // Graph rejects `attachments` inside a message PATCH; each one has to be
    // POSTed to the draft's attachments collection separately.
    const fileAttachments = updateParams.attachments && updateParams.attachments.length > 0
      ? buildFileAttachments(updateParams.attachments)
      : [];

    let response = { id: draftId, subject: updateParams.subject };
    if (Object.keys(updateMessage).length > 0) {
      response = await callGraphAPI(
        accessToken,
        'PATCH',
        `${prefix}/messages/${draftId}`,
        updateMessage,
        null
      );
    }

    for (const attachment of fileAttachments) {
      await callGraphAPI(
        accessToken,
        'POST',
        `${prefix}/messages/${draftId}/attachments`,
        attachment,
        null
      );
    }

    const attachmentNote = fileAttachments.length > 0
      ? `\nAttachments added: ${fileAttachments.length}`
      : '';

    return {
      content: [{
        type: "text",
        text: `Draft updated successfully!\nDraft ID: ${response.id}\nSubject: ${response.subject || '(No subject)'}${attachmentNote}`
      }]
    };
  } catch (error) {
    console.error('Error updating draft:', error);
    return {
      content: [{ type: "text", text: `Error updating draft: ${error.message}` }]
    };
  }
}

async function sendDraft(accessToken, params) {
  try {
    const policyError = await enforceMailPolicy('send_draft', params);
    if (policyError) {
      return {
        content: [{ type: "text", text: policyError }]
      };
    }

    const { draftId, mailbox } = params;

    if (!draftId) {
      return {
        content: [{
          type: "text",
          text: "Missing required parameter: draftId"
        }]
      };
    }
    validateId(draftId, 'draftId');

    const gateRefusal = await recipientGateRefusal('send_draft', async () => {
      const draft = await callGraphAPI(accessToken, 'GET', `${config.getMailboxPrefix(mailbox)}/messages/${draftId}`,
        null, { $select: 'toRecipients,ccRecipients,bccRecipients' });
      return [draft.toRecipients, draft.ccRecipients, draft.bccRecipients];
    }, params);
    if (gateRefusal) {
      return { content: [{ type: "text", text: gateRefusal }] };
    }

    // `send_draft` carries only a draftId -- the recipients live on the
    // server-side draft, so the recipient fence in enforceMailPolicy() cannot
    // see them. Resolve them here and refuse rather than strip: `draft` and
    // `update_draft` are both fenced, so a draft that names someone outside the
    // allowed list did not come from a policed path and should not be sent.
    if (recipientRestrictionActive()) {
      const draftMsg = await callGraphAPI(
        accessToken,
        'GET',
        `${config.getMailboxPrefix(mailbox)}/messages/${draftId}`,
        null,
        { $select: 'toRecipients,ccRecipients,bccRecipients' }
      );
      const parts = [
        partitionRecipients(draftMsg.toRecipients),
        partitionRecipients(draftMsg.ccRecipients),
        partitionRecipients(draftMsg.bccRecipients)
      ];
      const removed = [...new Set(parts.flatMap(x => x.removed))];
      if (removed.length) {
        const reason =
          `Blocked by communication-agent policy: draft ${draftId} names recipient(s) `
          + `outside this agent's allowed list (${removed.join(', ')}). Nothing was sent. `
          + `Re-create the draft with allowed recipients.`;
        await recordSideEffect('mail.send_draft', 'blocked', mailbox || null, { reason, draftId, removed });
        return { content: [{ type: "text", text: reason }] };
      }
      if (parts.every(x => x.kept.length === 0)) {
        const reason =
          `Blocked by communication-agent policy: draft ${draftId} has no resolvable `
          + `recipients. Nothing was sent.`;
        await recordSideEffect('mail.send_draft', 'blocked', mailbox || null, { reason, draftId });
        return { content: [{ type: "text", text: reason }] };
      }
    }

    // HOUSE-OFFICE-MCP-KEYED-SEND-COVERS-SENT-DRAFT-20261120: a keyed dispatch sending its draft goes out exactly once,
    // as a keyed `mail send` does: the sent ledger or Sent Items already holding the key answers "already sent".
    const prefix = config.getMailboxPrefix(mailbox);
    const once = sendOnce.sendOnceOf(typeof getExecutionPolicy === 'function' ? getExecutionPolicy() : null);
    let stampRejection = null;
    let ledgerError = null;
    if (once) {
      const prior = await sendOnce.alreadySent(once, prefix,
        (method, endpoint, body, query) => callGraphAPI(accessToken, method, endpoint, body, query));
      if (prior.sent) {
        await recordSideEffect('mail.send_draft', 'success', mailbox || null, {
          draftId, send_key: once.key, already_sent: true, witness: prior.witness,
          ...(prior.ledgerWriteError ? { ledger_write_failed: true, ledger_error: String(prior.ledgerWriteError).slice(0, 300) } : {})
        });
        return {
          content: [{ type: "text", text: `Email already sent for ${once.key} (${prior.witness}); the draft was not sent (${sendOnce.KEYED_DRAFT_RULING_ID}).` }]
        };
      }
      // The stamp, on whatever wrote the draft (the same value where `mail draft` already put it). It sends nothing,
      // so however it fails the draft is still sent, once: a stamp that cannot be put on never costs the email.
      try {
        await callGraphAPI(accessToken, 'PATCH', `${prefix}/messages/${draftId}`, sendOnce.draftStampPatch(once.key), null);
      } catch (error) {
        stampRejection = String(error.message || error).slice(0, 300);
        console.error(`[EMAIL] The send key could not be put on draft ${draftId} for ${once.key}; sending it unstamped: ${stampRejection}`);
      }
    }

    // deliverables/guard.DELIVERABLE_GUARD_RULE: the draft's attachments as Graph holds them. A draft carrying a house
    // deliverable is refused (its body is not the bytes office-mcp holds, so no token can bind it: send or reply
    // instead); the draft's version is read again after the check, so a draft changed meanwhile is not sent. After the
    // send-once answer and its stamp (an already-sent draft reads nothing; the stamp moves the version), before the send.
    const held = await heldDraft(accessToken, prefix, draftId);
    const guardRefusal = held.refusal || await deliverableRefusal({
      channel: 'mail', operation: 'send_draft', documents: held.documents, purpose: params.controlPurpose
    });
    if (guardRefusal) {
      return { content: [{ type: "text", text: guardRefusal }] };
    }
    if (await draftVersionNow(accessToken, prefix, draftId) !== held.version) {
      return { content: [{ type: "text", text: `OFFICE_DRAFT_CHANGED_DURING_CHECK: draft ${draftId} changed while its attachments were checked; nothing was sent; send it again` }] };
    }

    await sendDraftById(accessToken, prefix, draftId);

    if (once) {
      // Graph accepted the send: a ledger that cannot be written never fails the call (Sent Items is the witness).
      ledgerError = sendOnce.recordSent(once, {
        via: 'send_draft', draft_id: draftId, mailbox: mailbox || null, ruling: sendOnce.KEYED_DRAFT_RULING_ID,
        ...(stampRejection ? { stamp_rejected: true } : {})
      });
      if (ledgerError) {
        console.error(`[EMAIL] Sent ledger not written for ${once.key}: ${ledgerError}`);
      }
    }

    await recordSideEffect('mail.send_draft', 'success', mailbox || null, {
      draftId,
      ...(once ? { send_key: once.key } : {}),
      ...(stampRejection ? { stamp_rejected: true, stamp_rejection: stampRejection } : {}),
      ...(ledgerError ? { ledger_write_failed: true, ledger_error: String(ledgerError).slice(0, 300) } : {})
    });
    return {
      content: [{
        type: "text",
        text: "Draft sent successfully! The message has been moved to your Sent Items folder."
      }]
    };
  } catch (error) {
    console.error('Error sending draft:', error);
    await recordSideEffect('mail.send_draft', 'failed', params?.mailbox || null, {
      error: error.message,
      draftId: params?.draftId || null,
      ...unconfirmedDetails(error)
    });
    if (error && error.sendUnconfirmed) {
      let keyed = null;
      try {
        keyed = sendOnce.sendOnceOf(typeof getExecutionPolicy === 'function' ? getExecutionPolicy() : null);
      } catch (policyError) {
        keyed = null;
      }
      const keyedNote = keyed
        ? `\nThis send is keyed (${keyed.key}): a repeated send_draft asks Sent Items for that key first and sends ` +
          'nothing if the email is there, so after waiting a minute it is safe to send the draft again.'
        : '';
      return {
        content: [{ type: "text", text: `Draft send UNCONFIRMED: ${error.message}${keyedNote}` }]
      };
    }
    return {
      content: [{ type: "text", text: `Error sending draft: ${error.message}` }]
    };
  }
}

async function listDrafts(accessToken, params) {
  try {
    const { maxResults = 10, mailbox } = params;

    const queryParams = {
      $top: maxResults,
      $select: config.EMAIL_SELECT_FIELDS,
      $orderby: 'lastModifiedDateTime desc'
    };

    const response = await callGraphAPI(
      accessToken,
      'GET',
      `${config.getMailboxPrefix(mailbox)}/mailFolders/drafts/messages`,
      null,
      queryParams
    );

    if (!response.value || response.value.length === 0) {
      return {
        content: [{ type: "text", text: "No drafts found." }]
      };
    }

    const draftsList = response.value.map((draft, index) => {
      const toRecipients = draft.toRecipients?.map(r => r.emailAddress?.address || r.address).filter(Boolean).join(', ') || '(No recipients)';
      const attachments = draft.hasAttachments ? ' 📎' : '';
      return `${index + 1}. ${draft.subject || '(No subject)'}${attachments}
   To: ${toRecipients}
   Modified: ${new Date(draft.lastModifiedDateTime).toLocaleString()}
   ID: ${draft.id}`;
    }).join('\n\n');

    return {
      content: [{
        type: "text",
        text: `Found ${response.value.length} drafts:\n\n${draftsList}`
      }]
    };
  } catch (error) {
    console.error('Error listing drafts:', error);
    return {
      content: [{ type: "text", text: `Error listing drafts: ${error.message}` }]
    };
  }
}

// ============== UNIFIED MAIL ROUTER ==============

/**
 * Unified mail handler - single entry point for ALL email operations
 */
async function handleMail(args) {
  if (!args || typeof args !== 'object') {
    return {
      content: [{
        type: "text",
        text: "Invalid args: expected an object with 'operation' parameter"
      }]
    };
  }

  const { operation, ...params } = args;

  if (!operation) {
    return {
      content: [{
        type: "text",
        text: "Missing required parameter: operation. Valid operations: list, read, get_attachment, cleanup_attachment, send, reply, draft_reply_all, draft, update_draft, send_draft, list_drafts, search, move, list_folders, create_folder, list_rules, create_rule, focused, list_categories, create_category, apply_category, remove_category"
      }]
    };
  }

  try {
    switch (operation) {
      // Core email operations
      case 'list':
      case 'read':
      case 'get_attachment':
      case 'cleanup_attachment':
      case 'send':
      case 'reply':
      case 'draft_reply_all':
      case 'draft':
      case 'update_draft':
      case 'send_draft':
      case 'list_drafts':
        return await handleEmail(args);

      // Search
      case 'search':
        return await handleEmailSearch(params);

      // Move
      case 'move':
        return await handleEmailMove(params);

      // Folder operations
      case 'list_folders':
        return await handleEmailFolder({ operation: 'list', ...params });
      case 'create_folder':
        return await handleEmailFolder({ operation: 'create', ...params });

      // Rules operations
      case 'list_rules':
        return await handleEmailRules({ operation: 'list', ...params });
      case 'create_rule':
        return await handleEmailRules({ operation: 'create', ...params });

      // Focused inbox
      case 'focused': {
        const accessToken = await ensureAuthenticated();
        return await getFocusedInbox(accessToken, params);
      }

      // Categories operations
      case 'list_categories':
        return await handleEmailCategories({ operation: 'list', ...params });
      case 'create_category':
        return await handleEmailCategories({ operation: 'create', ...params });
      case 'apply_category':
        return await handleEmailCategories({ operation: 'apply', ...params });
      case 'remove_category':
        return await handleEmailCategories({ operation: 'remove', ...params });

      default:
        return {
          content: [{
            type: "text",
            text: `Invalid operation: ${operation}. Valid operations: list, read, get_attachment, cleanup_attachment, send, reply, draft_reply_all, draft, update_draft, send_draft, list_drafts, search, move, list_folders, create_folder, list_rules, create_rule, focused, list_categories, create_category, apply_category, remove_category`
          }]
        };
    }
  } catch (error) {
    console.error(`Error in mail ${operation}:`, error);
    return {
      content: [{ type: "text", text: `Error in mail ${operation}: ${error.message}` }]
    };
  }
}

// Export consolidated single tool
const emailTools = [
  {
    name: "mail",
    description: "Unified email management. draft_reply_all creates a threaded reply-all draft and never sends it (it takes emailId, body, mailbox, attachments, cc and bcc, ADDS cc/bcc to the reply-all recipients, and refuses any other parameter by name); reply/send/send_draft are transmission operations.",
    inputSchema: {
      type: "object",
      properties: {
        operation: {
          type: "string",
          enum: [
            "list", "read", "get_attachment", "cleanup_attachment",
            "send", "reply", "draft_reply_all", "draft", "update_draft", "send_draft", "list_drafts",
            "search", "move",
            "list_folders", "create_folder",
            "list_rules", "create_rule",
            "focused",
            "list_categories", "create_category", "apply_category", "remove_category"
          ],
          description: "The operation to perform"
        },
        // Core email parameters
        emailId: { type: "string", description: "Email ID (for read, get_attachment, reply, draft_reply_all, move, apply_category)" },
        attachmentId: { type: "string", description: "Attachment ID (for get_attachment — get IDs from read)" },
        path: { type: "string", description: "Local file path (for cleanup_attachment)" },
        to: {
          type: "array",
          items: { type: "string" },
          description: "Recipient email addresses (for send/draft/reply)"
        },
        subject: { type: "string", description: "Email subject (for send/draft)" },
        body: { type: "string", description: "Email body in HTML format (for send/draft/reply/draft_reply_all)" },
        cc: {
          type: "array",
          items: { type: "string" },
          description: "CC recipients"
        },
        bcc: {
          type: "array",
          items: { type: "string" },
          description: "BCC recipients"
        },
        replyAll: { type: "boolean", description: "Reply to all recipients (for reply). draft_reply_all is always reply-all and draft-only." },
        attachments: {
          type: "array",
          items: { type: "string" },
          description: "Local file paths to attach (for send/reply/draft/update_draft). Files must be < 3 MB each. On update_draft these are added to the existing draft, not replaced."
        },
        draftId: { type: "string", description: "Draft ID (for update_draft, send_draft)" },
        sendGuardConfirm: { type: "string", description: "The send_guard confirm token (send/reply): required when an attachment is a house-numbered deliverable; its preview receipt must record exactly these attachments, every recipient and this body. send_draft never sends a house deliverable" },
        controlPurpose: { type: "string", enum: ["review", "issue"], description: "The purpose the attachments are checked at (send/reply/send_draft; default issue, as send_guard --control-purpose)" },
        // Search parameters
        query: { type: "string", description: "Search text or KQL syntax (for search)" },
        from: { type: "string", description: "Filter by sender email (for search)" },
        hasAttachments: { type: "boolean", description: "Filter by attachments (for search)" },
        isRead: { type: "boolean", description: "Filter by read/unread (for search)" },
        importance: { type: "string", enum: ["high", "normal", "low"], description: "Filter by importance" },
        startDate: { type: "string", description: "Start date - ISO or relative 7d/1w/1m/1y (for search)" },
        endDate: { type: "string", description: "End date - ISO or relative (for search)" },
        folderName: { type: "string", description: "Folder name: inbox/sent/drafts/deleted/junk/archive (for search)" },
        useRelevance: { type: "boolean", description: "Sort by relevance (for search)" },
        includeDeleted: { type: "boolean", description: "Include deleted items (for search)" },
        // Move parameters
        emailIds: { type: "array", items: { type: "string" }, description: "Email IDs to move (for move)" },
        destinationFolderId: { type: "string", description: "Destination folder ID (for move)" },
        batch: { type: "boolean", description: "Use batch processing (for move)" },
        // Folder parameters
        folderId: { type: "string", description: "Folder ID (for list, search)" },
        displayName: { type: "string", description: "Name (for create_folder, create_rule, create_category)" },
        parentFolderId: { type: "string", description: "Parent folder ID (for create_folder)" },
        // Rule parameters
        enhanced: { type: "boolean", description: "Enhanced mode for rules" },
        fromAddresses: { type: "array", items: { type: "string" }, description: "From filter (for create_rule)" },
        moveToFolder: { type: "string", description: "Move-to folder ID (for create_rule)" },
        forwardTo: { type: "array", items: { type: "string" }, description: "Forward-to emails (for create_rule)" },
        subjectContains: { type: "array", items: { type: "string" }, description: "Subject keywords (for create_rule)" },
        // Category parameters
        categories: { type: "array", items: { type: "string" }, description: "Categories (for apply/remove)" },
        color: { type: "string", description: "Category color preset0-preset24 (for create_category)" },
        categoryId: { type: "string", description: "Category ID (for update/delete)" },
        // Common
        maxResults: { type: "number", description: "Maximum number of results" },
        mailbox: { type: "string", description: "Mailbox to access (default: authenticated user). Use for shared mailboxes." }
      },
      required: ["operation"]
    },
    outputSchema: mailOutputSchema,
    handler: async args => withMailStructuredContent(await safeMailHandler(args))
  }
];

const safeMailHandler = safeTool('mail', handleMail);

/**
 * Render an email body as readable text.
 *
 * Outlook HTML bodies routinely run 50-70 KB of style blocks, MSO conditionals and
 * inline attributes wrapping a few hundred words. Returning that raw made ordinary
 * emails overflow the caller's token budget, so a routine "read this email" failed on
 * message size alone. Strip to text and keep the raw HTML out of the transcript.
 */
function renderEmailBody(body) {
  if (!body || !body.content) return '(empty body)';
  if (String(body.contentType).toLowerCase() !== 'html') return body.content;

  const text = body.content
    .replace(/<!--[\s\S]*?-->/g, ' ')
    .replace(/<(script|style|head)[\s\S]*?<\/\1>/gi, ' ')
    .replace(/<\/(p|div|tr|li|h[1-6])>/gi, '\n')
    .replace(/<br\s*\/?>/gi, '\n')
    .replace(/<[^>]+>/g, ' ')
    .replace(/&nbsp;?/gi, ' ')
    .replace(/&amp;/gi, '&')
    .replace(/&lt;/gi, '<')
    .replace(/&gt;/gi, '>')
    .replace(/&quot;/gi, '"')
    .replace(/&#39;|&apos;/gi, "'")
    .replace(/[ \t]+/g, ' ')
    // Trim each line BEFORE collapsing blank runs -- otherwise space-only lines survive
    // the collapse and only become empty afterwards, leaving the wall of whitespace.
    .split('\n').map((l) => l.trim()).join('\n')
    .replace(/\n{3,}/g, '\n\n')
    .trim();

  return text || '(no text content)';
}

module.exports = { emailTools, renderEmailBody };
