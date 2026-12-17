/**
 * Consolidated Teams Chat Module
 * 
 * Provides a unified interface for all Teams chat operations including:
 * - Listing and creating chats
 * - Getting and managing chat details
 * - Working with chat messages
 * - Managing chat members
 * - Handling message replies
 * - Working with chat attachments
 */

const { ensureAuthenticated } = require('../../auth');
const { enforceTeamsPolicy } = require('../../policy');
const { callGraphAPI } = require('../../utils/graph-api');
const config = require('../../config');

/**
 * Main handler for teams_chat operations
 * @param {Object} args - The operation arguments
 * @returns {Object} - MCP response
 */
async function handleTeamsChat(args) {
  // First extract the original operation parameter
  let { operation, ...params } = args;
  
  // Map legacy operation names to new ones for backward compatibility
  const operationMappings = {
    'get': 'get_message',      // Legacy chat_messages operation mapping
    'send': 'send_message',    // Legacy chat_messages operation mapping
    'update': 'update_message', // Legacy chat_messages operation mapping
    'delete': 'delete_message'  // Legacy chat_messages operation mapping
  };
  
  // Special handling for backward compatibility with chat_messages tool
  // If the client is using the old chat_messages tool pattern, adjust accordingly
  if (args.chatId && args.messageId && !operation) {
    // This looks like a legacy get_message call
    operation = 'get_message';
  } else if (args.chatId && args.content && !operation) {
    // This looks like a legacy send_message call
    operation = 'send_message';
  }
  
  // Map legacy operation names
  if (operation && operationMappings[operation]) {
    console.error(`Mapping legacy operation '${operation}' to '${operationMappings[operation]}'`);
    operation = operationMappings[operation];
  }
  
  if (!operation) {
    return {
      content: [{ 
        type: "text", 
        text: "Missing required parameter: operation. Valid operations are: list, create, get, update, delete, list_messages, get_message, send_message, update_message, delete_message, list_members, add_member, remove_member" 
      }]
    };
  }
  
  try {
    console.error(`teams_chat operation: ${operation}`);
    console.error('teams_chat params:', JSON.stringify(params));
    
    const accessToken = await ensureAuthenticated();
    
    // Teams is a second delivery network the mail fence cannot see into: a chat
    // or channel may contain external guests, and membership is not visible from
    // these arguments. Gate the write capability itself.
    const TEAMS_WRITES = new Set([
      'create', 'update', 'delete',
      'send_message', 'update_message', 'delete_message',
      'add_member', 'remove_member'
    ]);
    if (TEAMS_WRITES.has(operation)) {
      const policyError = await enforceTeamsPolicy({ operation, ...params });
      if (policyError) {
        return { content: [{ type: "text", text: policyError }] };
      }
    }

    switch (operation) {
      case 'list':
        return await listChats(accessToken, params);
      case 'create':
        return await createChat(accessToken, params);
      case 'get':
        return await getChat(accessToken, params);
      case 'update':
        return await updateChat(accessToken, params);
      case 'delete':
        return await deleteChat(accessToken, params);
      case 'list_messages':
        return await listChatMessages(accessToken, params);
      case 'get_message':
        return await getChatMessage(accessToken, params);
      case 'send_message':
        return await sendChatMessage(accessToken, params);
      case 'update_message':
        return await updateChatMessage(accessToken, params);
      case 'delete_message':
        return await deleteChatMessage(accessToken, params);
      case 'list_members':
        return await listChatMembers(accessToken, params);
      case 'add_member':
        return await addChatMember(accessToken, params);
      case 'remove_member':
        return await removeChatMember(accessToken, params);
      default:
        return {
          content: [{ 
            type: "text", 
            text: `Invalid operation: ${operation}. Valid operations are: list, create, get, update, delete, list_messages, get_message, send_message, update_message, delete_message, list_members, add_member, remove_member` 
          }]
        };
    }
  } catch (error) {
    console.error(`Error in teams_chat ${operation}:`, error);
    return {
      content: [{ type: "text", text: `Error in teams_chat operation: ${error.message}` }]
    };
  }
}

/**
 * List all chats the user is part of
 */
async function listChats(accessToken, params) {
  const { maxResults = 50 } = params;
  
  const response = await callGraphAPI(
    accessToken,
    'GET',
    'me/chats',
    null,
    {
      $top: maxResults,
      $expand: 'members',
      $select: 'id,topic,webUrl,chatType,createdDateTime,lastUpdatedDateTime'
    }
  );
  
  if (!response.value || response.value.length === 0) {
    return {
      content: [{ type: "text", text: "No chats found." }]
    };
  }
  
  // Format the chat list
  const chatList = response.value.map((chat, index) => {
    const chatType = getChatTypeName(chat.chatType);
    const memberCount = chat.members?.length || 0;
    
    // Create a descriptive name for the chat
    let chatName = chat.topic || 'Unnamed chat';
    if (!chat.topic) {
      if (chat.members && chat.members.length > 0) {
        // Create a name from first 3 members for untitled chats
        const memberNames = chat.members
          .filter(m => m.displayName)
          .map(m => m.displayName)
          .slice(0, 3);
        
        if (memberNames.length > 0) {
          chatName = memberNames.join(', ');
          if (chat.members.length > 3) {
            chatName += `, +${chat.members.length - 3} more`;
          }
        }
      }
    }
    
    return `${index + 1}. ${chatName}\n   ID: ${chat.id}\n   Type: ${chatType}\n   Members: ${memberCount}\n   Last updated: ${formatDate(chat.lastUpdatedDateTime)}\n`;
  }).join('\n');
  
  return {
    content: [{ 
      type: "text", 
      text: `Found ${response.value.length} chats:\n\n${chatList}` 
    }]
  };
}

/**
 * Create a new chat
 */
/**
 * Accept members as an array, a JSON-array string or a comma-separated string.
 * MCP clients that see no declared array type deliver the value as a string.
 */
function normalizeMembers(raw) {
  if (Array.isArray(raw)) return raw.map(String).map(s => s.trim()).filter(Boolean);
  if (typeof raw !== 'string' || !raw.trim()) return [];
  const text = raw.trim();
  if (text.startsWith('[')) {
    try {
      const parsed = JSON.parse(text);
      if (Array.isArray(parsed)) return parsed.map(String).map(s => s.trim()).filter(Boolean);
    } catch (_) { /* fall through to comma split */ }
  }
  return text.split(',').map(s => s.trim()).filter(Boolean);
}

async function createChat(accessToken, params) {
  const { topic } = params;
  let members = normalizeMembers(params.members);

  // Graph requires BOTH participants for a one-on-one chat, including the caller.
  // A single other member means "direct message that person".
  let chatType = members.length > 1 ? 'group' : 'oneOnOne';
  if (members.length === 1) {
    const me = await callGraphAPI(accessToken, 'GET', 'me', null, { $select: 'id,userPrincipalName,mail' });
    const self = [me.id, me.userPrincipalName, me.mail].filter(Boolean).map(s => s.toLowerCase());
    if (!self.includes(members[0].toLowerCase())) members = [me.id, members[0]];
    chatType = 'oneOnOne';
  }

  if (!members || members.length === 0) {
    return {
      content: [{ 
        type: "text", 
        text: "Missing required parameter: members. Please provide an array of member identifiers (user IDs or emails)." 
      }]
    };
  }
  
  // Create the chat object
  const newChat = {
    chatType,
    members: members.map(member => ({
      '@odata.type': '#microsoft.graph.aadUserConversationMember',
      roles: ['owner'],
      'user@odata.bind': `https://graph.microsoft.com/v1.0/users('${member}')`
    }))
  };
  
  // Add the topic for group chats
  if (topic && chatType === 'group') {
    newChat.topic = topic;
  }
  
  const response = await callGraphAPI(
    accessToken,
    'POST',
    'chats',
    newChat
  );
  
  return {
    content: [{ 
      type: "text", 
      text: `Chat created successfully!\nID: ${response.id}\nType: ${getChatTypeName(response.chatType)}\nTopic: ${response.topic || 'Not specified'}` 
    }]
  };
}

/**
 * Get details about a specific chat
 */
async function getChat(accessToken, params) {
  const { chatId } = params;
  
  if (!chatId) {
    return {
      content: [{ 
        type: "text", 
        text: "Missing required parameter: chatId" 
      }]
    };
  }
  
  const chat = await callGraphAPI(
    accessToken,
    'GET',
    `chats/${chatId}`,
    null,
    {
      $expand: 'members'
    }
  );
  
  // Format chat details
  const chatType = getChatTypeName(chat.chatType);
  const memberCount = chat.members?.length || 0;
  
  let chatDetails = `Chat: ${chat.topic || 'Untitled chat'}\n`;
  chatDetails += `ID: ${chat.id}\n`;
  chatDetails += `Type: ${chatType}\n`;
  chatDetails += `Created: ${formatDate(chat.createdDateTime)}\n`;
  chatDetails += `Last updated: ${formatDate(chat.lastUpdatedDateTime)}\n\n`;
  
  // Add member details
  if (chat.members && chat.members.length > 0) {
    chatDetails += `Members (${memberCount}):\n`;
    chat.members.forEach((member, index) => {
      const displayName = member.displayName || 'Unknown user';
      const email = member.email || 'No email';
      const roles = member.roles && member.roles.length > 0 ? member.roles.join(', ') : 'member';
      
      chatDetails += `${index + 1}. ${displayName}\n   Email: ${email}\n   Roles: ${roles}\n`;
    });
  }
  
  return {
    content: [{ type: "text", text: chatDetails }]
  };
}

/**
 * Update a chat (currently only topic can be updated)
 */
async function updateChat(accessToken, params) {
  const { chatId, topic } = params;
  
  if (!chatId) {
    return {
      content: [{ 
        type: "text", 
        text: "Missing required parameter: chatId" 
      }]
    };
  }
  
  if (!topic) {
    return {
      content: [{ 
        type: "text", 
        text: "Missing parameter: topic. Currently only the topic can be updated." 
      }]
    };
  }
  
  await callGraphAPI(
    accessToken,
    'PATCH',
    `chats/${chatId}`,
    {
      topic
    }
  );
  
  return {
    content: [{ type: "text", text: "Chat updated successfully!" }]
  };
}

/**
 * Delete a chat
 */
async function deleteChat(accessToken, params) {
  const { chatId } = params;
  
  if (!chatId) {
    return {
      content: [{ 
        type: "text", 
        text: "Missing required parameter: chatId" 
      }]
    };
  }
  
  await callGraphAPI(
    accessToken,
    'DELETE',
    `chats/${chatId}`
  );
  
  return {
    content: [{ type: "text", text: "Chat deleted successfully!" }]
  };
}

/**
 * List messages in a chat, newest first.
 *
 * Graph returns a chat's messages a page at a time (often fewer than $top) with @odata.nextLink for the rest, so this
 * follows nextLink until maxResults messages are collected (default 25, at most 1000). `before` (ISO date/time) starts
 * the listing below that time (server-side: createdDateTime lt, with $orderby createdDateTime desc); `after` stops it
 * once messages are older than that time. When more remain, the output names the `before` value that continues it.
 */
const MAX_LIST_MESSAGES = 1000;
const GRAPH_CHAT_MESSAGES_PAGE = 50;

function parseInstant(value, name) {
  if (value === undefined || value === null || value === '') return null;
  const date = new Date(value);
  if (Number.isNaN(date.getTime())) {
    throw new Error(`Invalid ${name}: ${value} (an ISO date or date/time is expected)`);
  }
  return date;
}

async function listChatMessages(accessToken, params) {
  const { chatId } = params;

  if (!chatId) {
    return {
      content: [{
        type: "text",
        text: "Missing required parameter: chatId"
      }]
    };
  }

  let before;
  let after;
  try {
    before = parseInstant(params.before, 'before');
    after = parseInstant(params.after, 'after');
  } catch (error) {
    return { content: [{ type: "text", text: error.message }] };
  }
  const requested = parseInt(params.maxResults ?? 25, 10);
  const maxResults = Math.min(Math.max(Number.isFinite(requested) ? requested : 25, 1), MAX_LIST_MESSAGES);

  const query = {
    $top: Math.min(GRAPH_CHAT_MESSAGES_PAGE, maxResults),
    $orderby: 'createdDateTime desc'
  };
  if (before) {
    query.$filter = `createdDateTime lt ${before.toISOString()}`;
  }

  const messages = [];
  let response = await callGraphAPI(accessToken, 'GET', `chats/${chatId}/messages`, null, query);
  let reachedAfter = false;
  let more = false;
  let pages = 1;
  for (;;) {
    const page = response.value || [];
    let index = 0;
    for (; index < page.length; index += 1) {
      const message = page[index];
      if (after && new Date(message.createdDateTime) < after) {
        reachedAfter = true;
        break;
      }
      if (messages.length >= maxResults) break;
      messages.push(message);
    }
    const nextLink = response['@odata.nextLink'];
    if (reachedAfter) break;
    if (messages.length >= maxResults) {
      more = index < page.length || Boolean(nextLink);
      break;
    }
    if (!nextLink) break;
    response = await callGraphAPI(accessToken, 'GET', nextLink);
    pages += 1;
  }

  if (messages.length === 0) {
    return {
      content: [{ type: "text", text: "No messages found in this chat." }]
    };
  }

  // Format the message list
  const messageList = messages.map((message, index) => {
    const sender = message.from?.user?.displayName || message.from?.user?.id || message.from?.application?.displayName || 'Unknown';
    const createdTime = formatDate(message.createdDateTime);
    const hasAttachments = message.attachments && message.attachments.length > 0;
    const contentPreview = message.body?.content ? truncateContent(message.body.content, 100) : 'No content';

    return `${index + 1}. From: ${sender} (${createdTime})\n   ID: ${message.id}\n   ${hasAttachments ? 'Has attachments' : 'No attachments'}\n   ${contentPreview}\n`;
  }).join('\n');

  const oldest = messages[messages.length - 1].createdDateTime;
  const window = [before ? `before ${before.toISOString()}` : null, after ? `after ${after.toISOString()}` : null]
    .filter(Boolean).join(', ');
  const footer = more
    ? `\n\nMore messages are older than these: call list_messages again with before: "${oldest}".`
    : '';

  return {
    content: [{
      type: "text",
      text: `Found ${messages.length} messages in chat (newest first${window ? `, ${window}` : ''}; ${pages} page${pages === 1 ? '' : 's'}):\n\n${messageList}${footer}`
    }]
  };
}

/**
 * A quoted message (a reply's messageReference attachment): the quoted message's id, sender and preview, from the
 * attachment's JSON content, so the quoted message can be read with get_message.
 */
function describeMessageReference(attachment) {
  let reference;
  try {
    reference = typeof attachment.content === 'string' ? JSON.parse(attachment.content) : attachment.content;
  } catch (error) {
    return '';
  }
  if (!reference || typeof reference !== 'object') return '';
  const sender = reference.messageSender?.user?.displayName || reference.messageSender?.application?.displayName || 'Unknown';
  const id = reference.messageId || attachment.id || 'unknown';
  const preview = reference.messagePreview ? ` "${String(reference.messagePreview).replace(/\s+/g, ' ').trim()}"` : '';
  return `\n      Quotes message ${id} from ${sender}:${preview}`;
}

/**
 * Get a specific chat message
 */
async function getChatMessage(accessToken, params) {
  const { chatId, messageId } = params;
  
  if (!chatId || !messageId) {
    return {
      content: [{ 
        type: "text", 
        text: "Missing required parameters. Please provide chatId and messageId." 
      }]
    };
  }
  
  const message = await callGraphAPI(
    accessToken,
    'GET',
    `chats/${chatId}/messages/${messageId}`
  );
  
  const sender = message.from?.user?.displayName || message.from?.user?.id || message.from?.application?.displayName || 'Unknown';
  const createdTime = formatDate(message.createdDateTime);
  
  let content = 'No content';
  if (message.body?.content) {
    // Attempt to remove HTML from the content
    content = message.body.content
      .replace(/<[^>]*>/g, ' ') // Replace HTML tags with space
      .replace(/&nbsp;/g, ' ')  // Replace &nbsp; with space
      .replace(/\s+/g, ' ')     // Collapse multiple spaces
      .trim();
  }
  
  // Check for attachments
  let attachments = 'No attachments';
  if (message.attachments && message.attachments.length > 0) {
    attachments = message.attachments.map((attachment, index) => {
      const line = `   ${index + 1}. ${attachment.name || 'Unnamed'} (${attachment.contentType || 'Unknown type'})`;
      return attachment.contentType === 'messageReference' ? `${line}${describeMessageReference(attachment)}` : line;
    }).join('\n');
  }
  
  // Check if this is a reply to another message
  let replyInfo = '';
  if (message.replyToId) {
    replyInfo = `\nReply to message: ${message.replyToId}\n`;
  }
  
  const messageDetails = `From: ${sender}\nTime: ${createdTime}\nID: ${message.id}${replyInfo}\n\nContent:\n${content}\n\nAttachments:\n${attachments}`;
  
  return {
    content: [{ type: "text", text: messageDetails }]
  };
}

/**
 * Send a message to a chat
 */
async function sendChatMessage(accessToken, params) {
  const { chatId, content, replyToId, attachments } = params;
  
  if (!chatId || !content) {
    return {
      content: [{ 
        type: "text", 
        text: "Missing required parameters. Please provide chatId and content." 
      }]
    };
  }
  
  const messageData = {
    body: {
      content,
      contentType: content.includes('<') ? 'html' : 'text'
    }
  };
  
  // Add reply information if this is a reply
  if (replyToId) {
    messageData.replyToId = replyToId;
  }
  
  // Add attachments if present
  if (attachments && Array.isArray(attachments) && attachments.length > 0) {
    messageData.attachments = attachments.map(attachment => {
      const { name, contentUrl, contentType } = attachment;
      return { name, contentUrl, contentType };
    });
  }
  
  const response = await callGraphAPI(
    accessToken,
    'POST',
    `chats/${chatId}/messages`,
    messageData
  );
  
  return {
    content: [{ 
      type: "text", 
      text: `Message sent successfully!\nID: ${response.id}` 
    }]
  };
}

/**
 * Update a chat message
 */
async function updateChatMessage(accessToken, params) {
  const { chatId, messageId, content } = params;
  
  if (!chatId || !messageId || !content) {
    return {
      content: [{ 
        type: "text", 
        text: "Missing required parameters. Please provide chatId, messageId, and content." 
      }]
    };
  }
  
  const messageData = {
    body: {
      content,
      contentType: content.includes('<') ? 'html' : 'text'
    }
  };
  
  await callGraphAPI(
    accessToken,
    'PATCH',
    `chats/${chatId}/messages/${messageId}`,
    messageData
  );
  
  return {
    content: [{ type: "text", text: "Message updated successfully!" }]
  };
}

/**
 * Delete a chat message
 */
async function deleteChatMessage(accessToken, params) {
  const { chatId, messageId } = params;
  
  if (!chatId || !messageId) {
    return {
      content: [{ 
        type: "text", 
        text: "Missing required parameters. Please provide chatId and messageId." 
      }]
    };
  }
  
  await callGraphAPI(
    accessToken,
    'DELETE',
    `chats/${chatId}/messages/${messageId}`
  );
  
  return {
    content: [{ type: "text", text: "Message deleted successfully!" }]
  };
}

/**
 * List members of a chat
 */
async function listChatMembers(accessToken, params) {
  const { chatId } = params;
  
  if (!chatId) {
    return {
      content: [{ 
        type: "text", 
        text: "Missing required parameter: chatId" 
      }]
    };
  }
  
  const response = await callGraphAPI(
    accessToken,
    'GET',
    `chats/${chatId}/members`
  );
  
  if (!response.value || response.value.length === 0) {
    return {
      content: [{ type: "text", text: "No members found in this chat." }]
    };
  }
  
  // Format the member list
  const memberList = response.value.map((member, index) => {
    const displayName = member.displayName || 'Unknown user';
    const email = member.email || 'No email';
    const userId = member.userId || 'No ID';
    const roles = member.roles && member.roles.length > 0 ? member.roles.join(', ') : 'member';
    
    return `${index + 1}. ${displayName}\n   Email: ${email}\n   ID: ${userId}\n   Roles: ${roles}\n`;
  }).join('\n');
  
  return {
    content: [{ 
      type: "text", 
      text: `Found ${response.value.length} members in chat:\n\n${memberList}` 
    }]
  };
}

/**
 * Add a member to a chat
 */
async function addChatMember(accessToken, params) {
  const { chatId, userId, email, roles = ['member'] } = params;
  
  if (!chatId || (!userId && !email)) {
    return {
      content: [{ 
        type: "text", 
        text: "Missing required parameters. Please provide chatId and either userId or email." 
      }]
    };
  }
  
  // Determine the member to add
  let userIdentifier;
  if (userId) {
    userIdentifier = userId;
  } else if (email) {
    // Try to resolve email to user ID
    try {
      const userResponse = await callGraphAPI(
        accessToken,
        'GET',
        'users',
        null,
        {
          $filter: `mail eq '${email}' or userPrincipalName eq '${email}'`,
          $select: 'id'
        }
      );
      
      if (userResponse.value && userResponse.value.length > 0) {
        userIdentifier = userResponse.value[0].id;
      } else {
        return {
          content: [{ type: "text", text: `Unable to find a user with email: ${email}` }]
        };
      }
    } catch (error) {
      console.error('Error resolving email to user ID:', error);
      return {
        content: [{ type: "text", text: `Error resolving email to user ID: ${error.message}` }]
      };
    }
  }
  
  const memberData = {
    '@odata.type': '#microsoft.graph.aadUserConversationMember',
    roles: roles,
    'user@odata.bind': `https://graph.microsoft.com/v1.0/users('${userIdentifier}')`
  };
  
  const response = await callGraphAPI(
    accessToken,
    'POST',
    `chats/${chatId}/members`,
    memberData
  );
  
  return {
    content: [{ 
      type: "text", 
      text: `Member added successfully!\nID: ${response.id}` 
    }]
  };
}

/**
 * Remove a member from a chat
 */
async function removeChatMember(accessToken, params) {
  const { chatId, memberId } = params;
  
  if (!chatId || !memberId) {
    return {
      content: [{ 
        type: "text", 
        text: "Missing required parameters. Please provide chatId and memberId." 
      }]
    };
  }
  
  await callGraphAPI(
    accessToken,
    'DELETE',
    `chats/${chatId}/members/${memberId}`
  );
  
  return {
    content: [{ type: "text", text: "Member removed successfully!" }]
  };
}

/**
 * Helper function to get a friendly name for chat types
 */
function getChatTypeName(chatType) {
  switch (chatType) {
    case 'oneOnOne':
      return 'One-on-One Chat';
    case 'group':
      return 'Group Chat';
    case 'meeting':
      return 'Meeting Chat';
    default:
      return chatType || 'Unknown';
  }
}

/**
 * Helper function to format dates
 */
function formatDate(dateString) {
  if (!dateString) return 'Unknown';
  try {
    return new Date(dateString).toLocaleString();
  } catch (error) {
    return dateString;
  }
}

/**
 * Helper function to truncate content to a specific length
 */
function truncateContent(content, maxLength) {
  if (!content) return 'No content';
  
  // Remove HTML tags
  const plainText = content
    .replace(/<[^>]*>/g, ' ')  // Replace HTML tags with space
    .replace(/&nbsp;/g, ' ')   // Replace &nbsp; with space
    .replace(/\s+/g, ' ')      // Collapse multiple spaces
    .trim();
  
  if (plainText.length <= maxLength) {
    return plainText;
  }
  
  return plainText.substring(0, maxLength) + '...';
}

// Export the handler
module.exports = handleTeamsChat;