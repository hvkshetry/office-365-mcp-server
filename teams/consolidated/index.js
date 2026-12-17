/**
 * Consolidated Teams Tools Export
 * 
 * This module exports the consolidated Teams tools:
 * - teams_meeting: All meeting operations
 * - teams_channel: All channel operations
 * - teams_chat: All chat operations
 * 
 * Each tool is operation-based, providing a unified interface
 * for all Teams functionality.
 */

const handleTeamsMeeting = require('./teams_meeting');
const handleTeamsChannel = require('./teams_channel');
const handleTeamsChat = require('./teams_chat');
const { safeTool } = require('../../utils/errors');

// Define the tool schemas
const meetingToolSchema = {
  type: 'object',
  required: ['operation'],
  properties: {
    operation: {
      type: 'string',
      description: 'The operation to perform',
      enum: [
        'create', 'update', 'cancel', 'get', 'find_by_url',
        'list_transcripts', 'get_transcript', 'list_recordings', 
        'get_recording', 'get_participants', 'get_insights'
      ]
    }
  }
};

const channelToolSchema = {
  type: 'object',
  required: ['operation'],
  properties: {
    operation: {
      type: 'string',
      description: 'The operation to perform',
      enum: [
        'list', 'create', 'get', 'update', 'delete',
        'list_messages', 'get_message', 'create_message', 'reply_to_message',
        'list_members', 'add_member', 'remove_member', 'list_tabs'
      ]
    },
    images: {
      type: 'array',
      maxItems: 4,
      description: 'create_message / reply_to_message only: local PNG, JPEG or GIF files (max 3 MB each) '
        + 'shown inline in the post. Put {{image:1}}, {{image:2}}... in content to place each one; '
        + 'images without a placeholder are appended at the end.',
      items: {
        type: 'object',
        required: ['path'],
        properties: {
          path: { type: 'string', description: 'Absolute path to the image file' },
          alt: { type: 'string', description: 'Alt text (defaults to the file name)' }
        }
      }
    },
    files: {
      type: 'array',
      maxItems: 5,
      description: 'create_message / reply_to_message only: local documents to attach as Teams file '
        + 'cards: PDF (.pdf), Word (.docx), Excel (.xlsx) or PowerPoint (.pptx), max 25 MB each, '
        + 'no macros. Each is uploaded to the channel\'s own Files folder (readable by the team, '
        + 'no sharing link) and attached. Put {{file:1}}, {{file:2}}... in content to place each '
        + 'card; files without a placeholder are attached at the end. The type is checked from '
        + 'the file\'s bytes, not its name. If any file is rejected or fails to upload, nothing '
        + 'is posted.',
      items: {
        type: 'object',
        required: ['path'],
        properties: {
          path: { type: 'string', description: 'Absolute path to the document' },
          name: { type: 'string', description: 'File name shown in Teams (defaults to the file\'s name; must keep its extension)' }
        }
      }
    }
  }
};

const chatToolSchema = {
  type: 'object',
  required: ['operation'],
  properties: {
    operation: {
      type: 'string',
      description: 'The operation to perform',
      enum: [
        'list', 'create', 'get', 'update', 'delete',
        'list_messages', 'get_message', 'send_message', 'update_message', 'delete_message',
        'list_members', 'add_member', 'remove_member'
      ]
    },
    chatId: { type: 'string', description: 'Chat ID (for get, update, delete and the message and member operations)' },
    members: {
      type: 'array', items: { type: 'string' },
      description: 'create: user IDs or emails of the OTHER participants. One member = a one-on-one (direct) chat with you; two or more = a group chat.'
    },
    topic: { type: 'string', description: 'create (group chats only) / update: chat topic' },
    content: { type: 'string', description: 'send_message / update_message: message body (HTML allowed)' },
    messageId: { type: 'string', description: 'Message ID (for get_message, update_message, delete_message)' },
    replyToId: { type: 'string', description: 'send_message: message ID to reply to' },
    userId: { type: 'string', description: 'add_member: user ID (or use email)' },
    email: { type: 'string', description: 'add_member: user email (or use userId)' },
    roles: { type: 'array', items: { type: 'string' }, description: "add_member: roles, default ['member']" },
    memberId: { type: 'string', description: 'remove_member: conversation member ID' },
    maxResults: { type: 'number', description: 'list / list_messages: how many to return (list_messages follows Graph paging; default 25, at most 1000)' },
    before: { type: 'string', description: 'list_messages: only messages created before this ISO date/time (continues an earlier listing)' },
    after: { type: 'string', description: 'list_messages: stop at messages created before this ISO date/time' }
  }
};

// Export the tools
module.exports = [
  {
    name: 'teams_meeting',
    description: 'Teams meeting operations: create, update, cancel, find, list transcripts, get recordings, and more',
    inputSchema: meetingToolSchema,
    handler: safeTool('teams_meeting', handleTeamsMeeting)
  },
  {
    name: 'teams_channel',
    description: 'Teams channel operations: list, create, get, update, delete channels and manage messages, members, and tabs',
    inputSchema: channelToolSchema,
    handler: safeTool('teams_channel', handleTeamsChannel)
  },
  {
    name: 'teams_chat',
    description: 'Teams chat operations: list, create, get, update, delete chats and manage messages and members',
    inputSchema: chatToolSchema,
    handler: safeTool('teams_chat', handleTeamsChat)
  }
];