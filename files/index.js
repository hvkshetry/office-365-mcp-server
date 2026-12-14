/**
 * OneDrive and SharePoint Files module
 * Provides comprehensive file management capabilities
 */

const { ensureAuthenticated } = require('../auth');
const { callGraphAPI } = require('../utils/graph-api');
const { searchScans } = require('./scan-index');
const config = require('../config');
const { safeTool } = require('../utils/errors');
const { validateId } = require('../utils/validate');
const fs = require('fs');
const nodePath = require('path');
const os = require('os');
const crypto = require('crypto');
const { deliverableRefusal } = require('../deliverables/guard');

/**
 * Build the correct Graph API endpoint for a drive item.
 * - If driveId is provided, uses /drives/{driveId}/items/{fileId}  (cross-drive)
 * - Otherwise falls back to /me/drive/items/{fileId}               (user's OneDrive)
 */
function driveItemEndpoint(fileId, driveId) {
  validateId(fileId, 'fileId');
  if (driveId) {
    validateId(driveId, 'driveId');
    return `/drives/${driveId}/items/${fileId}`;
  }
  return `/me/drive/items/${fileId}`;
}

/**
 * Build the correct Graph API endpoint for a path-based drive item.
 * - If driveId is provided, uses /drives/{driveId}/root:{path}  (cross-drive)
 * - Otherwise falls back to /me/drive/root:{path}                (user's OneDrive)
 */
function drivePathEndpoint(path, driveId) {
  if (driveId) {
    validateId(driveId, 'driveId');
    return `/drives/${driveId}/root:${path}`;
  }
  return `/me/drive/root:${path}`;
}

/**
 * Build the correct Graph API endpoint for a parent folder by ID.
 * - If driveId is provided, uses /drives/{driveId}/items/{parentId}  (cross-drive)
 * - Otherwise falls back to /me/drive/items/{parentId}               (user's OneDrive)
 */
function driveParentEndpoint(parentId, driveId) {
  validateId(parentId, 'parentId');
  if (driveId) {
    validateId(driveId, 'driveId');
    return `/drives/${driveId}/items/${parentId}`;
  }
  return `/me/drive/items/${parentId}`;
}

function driveParentPathEndpoint(parentPath, driveId) {
  const raw = (parentPath || '').trim();

  // Already an endpoint: /me/drive/..., /drives/..., /sites/..., /groups/...
  if (/^\/(me\/drive|drives|sites|groups|users)\b/.test(raw)) {
    return raw;
  }

  let root = '/me/drive/root';
  if (driveId) {
    validateId(driveId, 'driveId');
    root = `/drives/${driveId}/root`;
  }

  const relative = raw.replace(/^\/+/, '').replace(/\/+$/, '');
  if (!relative) {
    return root;
  }
  return `${root}:/${relative.split('/').map(encodeURIComponent).join('/')}:`;
}

/**
 * Unified files handler for all file operations
 */
async function handleFiles(args) {
  const { operation, ...params } = args;
  
  if (!operation) {
    return {
      content: [{ 
        type: "text", 
        text: "Missing required parameter: operation. Valid operations are: list, get, upload, download, cleanup_download, delete, share, search, move, copy, create_folder" 
      }]
    };
  }
  
  try {
    const accessToken = await ensureAuthenticated();
    
    switch (operation) {
      case 'list':
        return await listFiles(accessToken, params);
      case 'get':
        return await getFile(accessToken, params);
      case 'upload':
        return await uploadFile(accessToken, params);
      case 'download':
        return await downloadFile(accessToken, params);
      case 'cleanup_download':
        return await cleanupDownload(params);
      case 'delete':
        return await deleteFile(accessToken, params);
      case 'share':
        return await shareFile(accessToken, params);
      case 'search':
        return await searchFiles(accessToken, params);
      case 'move':
        return await moveFile(accessToken, params);
      case 'copy':
        return await copyFile(accessToken, params);
      case 'create_folder':
        return await createFolder(accessToken, params);
      default:
        return {
          content: [{ 
            type: "text", 
            text: `Invalid operation: ${operation}. Valid operations are: list, get, upload, download, cleanup_download, delete, share, search, move, copy, create_folder` 
          }]
        };
    }
  } catch (error) {
    console.error(`Error in files ${operation}:`, error);
    return {
      content: [{ type: "text", text: `Error in files ${operation}: ${error.message}` }]
    };
  }
}

/**
 * List files in OneDrive or SharePoint
 */
async function listFiles(accessToken, params) {
  const { 
    path = '/me/drive/root',
    siteId,
    driveId,
    folderId,
    parentPath,
    maxResults = 50
  } = params;
  
  let endpoint = path;
  
  // Validate IDs before interpolation
  if (siteId) validateId(siteId, 'siteId');
  if (driveId) validateId(driveId, 'driveId');
  if (folderId) validateId(folderId, 'folderId');

  // Handle different contexts
  if (siteId && driveId) {
    endpoint = `/sites/${siteId}/drives/${driveId}/root`;
  } else if (siteId) {
    // Resolve default drive for the site
    endpoint = `/sites/${siteId}/drive/root`;
  } else if (driveId && folderId) {
    endpoint = `/drives/${driveId}/items/${folderId}`;
  } else if (folderId) {
    endpoint = `/me/drive/items/${folderId}`;
  } else if (parentPath) {
    // A caller who names a folder means that folder. Ignoring the name and listing the drive
    // root instead answers a question nobody asked, and reads as an empty or wrong folder.
    endpoint = driveParentPathEndpoint(parentPath, driveId);
  } else if (driveId) {
    endpoint = `/drives/${driveId}/root`;
  }
  
  const queryParams = {
    $select: 'id,name,size,file,folder,createdDateTime,lastModifiedDateTime,webUrl',
    $top: maxResults
  };
  
  const response = await callGraphAPI(
    accessToken,
    'GET',
    `${endpoint}/children`,
    null,
    queryParams
  );
  
  if (!response.value || response.value.length === 0) {
    return {
      content: [{ type: "text", text: "No files found in the specified location." }]
    };
  }
  
  const filesList = response.value.map((item, index) => {
    const type = item.folder ? 'Folder' : 'File';
    const size = item.size ? `${(item.size / 1024 / 1024).toFixed(2)} MB` : 'N/A';
    return `${index + 1}. [${type}] ${item.name}
   Size: ${size}
   Modified: ${new Date(item.lastModifiedDateTime).toLocaleString()}
   ID: ${item.id}`;
  }).join('\n\n');
  
  return {
    content: [{ 
      type: "text", 
      text: `Found ${response.value.length} items:\n\n${filesList}` 
    }]
  };
}

/**
 * Get file metadata
 */
async function getFile(accessToken, params) {
  const { fileId, path, driveId } = params;

  if (!fileId && !path) {
    return {
      content: [{
        type: "text",
        text: "Missing required parameter: fileId or path"
      }]
    };
  }

  const endpoint = fileId
    ? driveItemEndpoint(fileId, driveId)
    : drivePathEndpoint(path, driveId);

  const response = await callGraphAPI(
    accessToken,
    'GET',
    endpoint,
    null,
    {
      $select: 'id,name,size,file,folder,createdDateTime,lastModifiedDateTime,webUrl,@microsoft.graph.downloadUrl'
    }
  );
  
  let details = `Name: ${response.name}\n`;
  details += `Type: ${response.folder ? 'Folder' : 'File'}\n`;
  details += `Size: ${response.size ? `${(response.size / 1024 / 1024).toFixed(2)} MB` : 'N/A'}\n`;
  details += `Created: ${new Date(response.createdDateTime).toLocaleString()}\n`;
  details += `Modified: ${new Date(response.lastModifiedDateTime).toLocaleString()}\n`;
  details += `Web URL: ${response.webUrl}\n`;
  
  if (response['@microsoft.graph.downloadUrl']) {
    details += `Download URL: ${response['@microsoft.graph.downloadUrl']}\n`;
  }
  
  return {
    content: [{ type: "text", text: details }]
  };
}

/**
 * Upload a file to OneDrive
 */
async function uploadFile(accessToken, params) {
  const {
    fileName,
    content,
    contentBase64,
    parentPath = '/',
    parentId,
    driveId,
    conflictBehavior = 'rename', // rename, replace, fail
    controlPurpose
  } = params;
  
  const hasTextContent = typeof content === 'string' && content.length > 0;
  const hasBase64Content = typeof contentBase64 === 'string' && contentBase64.length > 0;
  if (!fileName || (!hasTextContent && !hasBase64Content)) {
    return {
      content: [{ 
        type: "text", 
        text: "Missing required parameters: fileName and exactly one of content or contentBase64"
      }]
    };
  }
  if (hasTextContent && hasBase64Content) {
    return {
      content: [{
        type: "text",
        text: "Provide exactly one of content or contentBase64"
      }]
    };
  }

  // One buffer: the bytes the deliverable guard decides are the bytes Graph receives (a string goes as UTF-8).
  let uploadContent = hasTextContent ? Buffer.from(content, 'utf8') : null;
  if (hasBase64Content) {
    if (contentBase64.length % 4 !== 0 || !/^[A-Za-z0-9+/]*={0,2}$/.test(contentBase64)) {
      return { content: [{ type: "text", text: "contentBase64 must be strict RFC 4648 base64" }] };
    }
    uploadContent = Buffer.from(contentBase64, 'base64');
    if (uploadContent.length === 0 || uploadContent.toString('base64') !== contentBase64) {
      return { content: [{ type: "text", text: "contentBase64 must be strict RFC 4648 base64" }] };
    }
  }
  
  // deliverables/guard.DELIVERABLE_GUARD_RULE: the upload's bytes under the name they are filed with, before the PUT.
  // The name checked must be the name filed: a path separator in fileName, or a query, fragment or /content in a
  // raw-endpoint parentPath, could file the bytes under another name than the one checked.
  if (/[\/\\]/.test(fileName) || /[\u0000-\u001f]/.test(fileName)) {
    return { content: [{ type: "text", text: `OFFICE_UPLOAD_TARGET_AMBIGUOUS: fileName ${JSON.stringify(fileName)} carries a path separator or control character; name the file alone and put its folder in parentPath; nothing was uploaded` }] };
  }
  if (typeof parentPath === 'string' && (/[?#]/.test(parentPath) || /\/content\b/i.test(parentPath))) {
    return { content: [{ type: "text", text: `OFFICE_UPLOAD_TARGET_AMBIGUOUS: parentPath ${JSON.stringify(parentPath)} carries a query, fragment or /content, so the file could be filed under another name than fileName; give the folder only; nothing was uploaded` }] };
  }
  const guardRefusal = await deliverableRefusal({
    channel: 'files', operation: 'upload', documents: [{ name: fileName, data: uploadContent }], purpose: controlPurpose
  });
  if (guardRefusal) {
    return { content: [{ type: "text", text: guardRefusal }] };
  }

  // Path-addressed upload: the base is either "<root>" or "<root>:/a/b:", and the filename is
  // appended inside the same path segment in each case, which the two shapes spell differently.
  const parentBase = driveParentPathEndpoint(parentPath, driveId);
  const pathUploadEndpoint = parentBase.endsWith(':')
    ? `${parentBase.slice(0, -1)}/${encodeURIComponent(fileName)}:/content`
    : `${parentBase}:/${encodeURIComponent(fileName)}:/content`;
  const endpoint = parentId
    ? `${driveParentEndpoint(parentId, driveId)}:/${encodeURIComponent(fileName)}:/content`
    : pathUploadEndpoint;
  
  const queryParams = {
    '@microsoft.graph.conflictBehavior': conflictBehavior
  };
  
  // For small files (< 4MB), use simple upload
  const response = await callGraphAPI(
    accessToken,
    'PUT',
    endpoint,
    uploadContent,
    queryParams,
    {
      'Content-Type': 'application/octet-stream'
    }
  );
  
  return {
    content: [{ 
      type: "text", 
      text: `File uploaded successfully!\nFile ID: ${response.id}\nName: ${response.name}\nSize: ${(response.size / 1024).toFixed(2)} KB` 
    }]
  };
}

/**
 * Download file content
 */
async function downloadFile(accessToken, params) {
  const { fileId, path, driveId } = params;

  if (!fileId && !path) {
    return {
      content: [{
        type: "text",
        text: "Missing required parameter: fileId or path"
      }]
    };
  }

  const endpoint = fileId
    ? `${driveItemEndpoint(fileId, driveId)}/content`
    : `${drivePathEndpoint(path, driveId)}:/content`;

  const metadataEndpoint = fileId
    ? driveItemEndpoint(fileId, driveId)
    : drivePathEndpoint(path, driveId);

  const metadata = await callGraphAPI(
    accessToken,
    'GET',
    metadataEndpoint,
    null,
    {
      $select: 'id,name,size,file,folder,webUrl,@microsoft.graph.downloadUrl'
    }
  );

  if (metadata.folder) {
    return {
      content: [{
        type: "text",
        text: "Cannot download a folder. Provide a fileId or path for a file."
      }]
    };
  }

  try {
    const content = await callGraphAPI(
      accessToken,
      'GET',
      endpoint
    );

    return formatDownloadedContent(content, metadata, fileId, driveId);
  } catch (error) {
    if (metadata['@microsoft.graph.downloadUrl']) {
      try {
        const content = await callGraphAPI(
          accessToken,
          'GET',
          metadata['@microsoft.graph.downloadUrl']
        );

        return formatDownloadedContent(content, metadata, fileId, driveId);
      } catch (downloadUrlError) {
        throw new Error(`Unable to download file content via Graph /content or downloadUrl. /content error: ${error.message}. downloadUrl error: ${downloadUrlError.message}`);
      }
    }

    throw error;
  }
}

function formatDownloadedContent(content, metadata, fileId, driveId) {
  const mimeType = metadata.file?.mimeType || 'application/octet-stream';
  const fileName = metadata.name || 'download';
  const source = [
    `File: ${fileName}`,
    `MIME Type: ${mimeType}`,
    metadata.size !== undefined ? `Size: ${metadata.size} bytes` : null,
    metadata.id ? `File ID: ${metadata.id}` : (fileId ? `File ID: ${fileId}` : null),
    driveId ? `Drive ID: ${driveId}` : null,
    `MCP Host: ${os.hostname()}`,
    `Path Scope: local-to-mcp-server-host`
  ].filter(Boolean).join('\n');

  if (Buffer.isBuffer(content)) {
    const localPath = saveDownloadedFile(content, fileName, metadata.id || fileId || metadata.webUrl || fileName);
    return {
      content: [{
        type: "text",
        text: `${source}\nLocal Path: ${localPath}\n\nDownloaded binary file to local temp storage. Use local document/media tools on this path from the same host running the MCP server. Clean up with: files { operation: "cleanup_download", path: "${localPath}" }`
      }]
    };
  }

  if (typeof content === 'string' && isTextLikeFile(fileName, mimeType)) {
    return {
      content: [{
        type: "text",
        text: `${source}\n\nFile content downloaded successfully.\nContent length: ${content.length} bytes\n\nContent:\n${content}`
      }]
    };
  }

  const buffer = Buffer.from(String(content), 'utf8');
  const localPath = saveDownloadedFile(buffer, fileName, metadata.id || fileId || metadata.webUrl || fileName);
  return {
    content: [{
      type: "text",
      text: `${source}\nLocal Path: ${localPath}\n\nDownloaded file to local temp storage because it is not a text-like response. Clean up with: files { operation: "cleanup_download", path: "${localPath}" }`
    }]
  };
}

function isTextLikeFile(fileName, mimeType) {
  const lowerName = (fileName || '').toLowerCase();
  const lowerMime = (mimeType || '').toLowerCase();

  if (lowerMime.startsWith('text/')) return true;
  if (lowerMime.includes('json') || lowerMime.includes('xml') || lowerMime.includes('csv')) return true;

  return ['.txt', '.md', '.csv', '.json', '.xml', '.html', '.htm', '.vtt', '.srt', '.log']
    .some(ext => lowerName.endsWith(ext));
}

function saveDownloadedFile(contentBuffer, originalName, uniqueSeed) {
  const tempDir = config.TEMP_FILES_PATH;

  if (!fs.existsSync(tempDir)) {
    fs.mkdirSync(tempDir, { recursive: true });
  }

  const safeName = (originalName || 'download').replace(/[^a-zA-Z0-9._-]/g, '_');
  const hash = crypto.createHash('sha256').update(String(uniqueSeed)).digest('hex').substring(0, 8);
  const filePath = nodePath.join(tempDir, `${Date.now()}_${hash}_${safeName}`);

  fs.writeFileSync(filePath, contentBuffer);
  return filePath;
}

async function cleanupDownload(params) {
  const { path } = params;

  if (!path) {
    return {
      content: [{
        type: "text",
        text: "Missing required parameter: path"
      }]
    };
  }

  const tempDir = config.TEMP_FILES_PATH;
  const resolvedTempDir = nodePath.resolve(tempDir);
  const resolvedPath = nodePath.resolve(path);

  if (!resolvedPath.startsWith(resolvedTempDir + nodePath.sep)) {
    return {
      content: [{
        type: "text",
        text: `Security: can only clean up files in ${tempDir}. Provided path is outside the temp directory.`
      }]
    };
  }

  if (!fs.existsSync(resolvedPath)) {
    return {
      content: [{ type: "text", text: "File not found or already cleaned up." }]
    };
  }

  fs.unlinkSync(resolvedPath);
  return {
    content: [{ type: "text", text: `Cleaned up downloaded file: ${resolvedPath}` }]
  };
}

/**
 * Delete a file or folder
 */
async function deleteFile(accessToken, params) {
  const { fileId, path, driveId } = params;

  if (!fileId && !path) {
    return {
      content: [{
        type: "text",
        text: "Missing required parameter: fileId or path"
      }]
    };
  }

  const endpoint = fileId
    ? driveItemEndpoint(fileId, driveId)
    : drivePathEndpoint(path, driveId);

  await callGraphAPI(
    accessToken,
    'DELETE',
    endpoint
  );
  
  return {
    content: [{ type: "text", text: "File/folder deleted successfully!" }]
  };
}

/**
 * Share a file
 */
async function shareFile(accessToken, params) {
  const {
    fileId,
    driveId,
    type = 'view', // view, edit, embed
    scope = 'anonymous', // anonymous, organization, users
    password,
    expirationDateTime,
    recipients
  } = params;

  if (!fileId) {
    return {
      content: [{
        type: "text",
        text: "Missing required parameter: fileId"
      }]
    };
  }

  const itemEndpoint = driveItemEndpoint(fileId, driveId);

  const body = {
    type: type,
    scope: scope
  };

  if (password) body.password = password;
  if (expirationDateTime) body.expirationDateTime = expirationDateTime;

  if (recipients && recipients.length > 0) {
    // Send sharing invitation
    const inviteBody = {
      requireSignIn: true,
      sendInvitation: true,
      roles: [type === 'edit' ? 'write' : 'read'],
      recipients: recipients.map(email => ({
        email: email
      })),
      message: "I've shared a file with you"
    };

    const response = await callGraphAPI(
      accessToken,
      'POST',
      `${itemEndpoint}/invite`,
      inviteBody
    );

    return {
      content: [{
        type: "text",
        text: `File shared successfully with ${recipients.join(', ')}`
      }]
    };
  } else {
    // Create sharing link
    const response = await callGraphAPI(
      accessToken,
      'POST',
      `${itemEndpoint}/createLink`,
      body
    );
    
    return {
      content: [{ 
        type: "text", 
        text: `Sharing link created:\n${response.link.webUrl}\nType: ${type}\nScope: ${scope}` 
      }]
    };
  }
}

/**
 * ANY_WORD_RULE: Microsoft Search returns only files holding every word, so one wrong word finds nothing. When a
 * query finds fewer than ANY_WORD_BELOW files, the same words are searched once more, any of them matching, and the
 * extra files are listed after the exact ones under their own heading. On 79 live questions about our own
 * documents (2026-12-14) the right file was in the answer for 66% instead of 47%, and empty answers fell from 12 to 1.
 */
const ANY_WORD_BELOW = 10;
const COMMON_WORDS = new Set(('the a an of for in on at to and or is are was were be been what which who whom where '
  + 'when why how much many does did do has have had with by from it its that this these those as under per into than '
  + 'then must should can could will would there their they we our you your').split(' '));

/**
 * A query's plain words and its property filters (filetype:pdf, author:x); quotes, brackets, AND and OR are dropped.
 * Null for a query that excludes something: its words alone would return that.
 */
function queryParts(query) {
  if (/\b(NOT|NEAR|ONEAR|XRANK)\b|(^|[\s(])-["\w]/.test(query)) return null;
  const filters = new Map();
  const rest = query.replace(/\b([A-Za-z]+)(:|[<>]=?|=)\s*("[^"]*"|[^\s()]+)/g, (filter, property) => {
    const key = property.toLowerCase();
    filters.set(key, [...(filters.get(key) || []), filter]);
    return ' ';
  });
  const words = [...new Set(rest.replace(/\b(AND|OR)\b/g, ' ').match(/[\p{L}\p{N}][\p{L}\p{N}_.\-/]*/gu) || [])]
    .filter(word => word.length > 1 && !COMMON_WORDS.has(word.toLowerCase()));
  return { words, filters };
}

/** The any-word form of a query, its filters still holding. Null when there are not two words to choose between. */
function anyWordQuery(query) {
  const { words, filters } = queryParts(query) || { words: [] };
  if (words.length < 2) return null;
  return [words.map(word => `"${word}"`), ...filters.values()].map(any => `(${any.join(' OR ')})`).join(' AND ');
}

/** The words to look for in scanned PDFs; none when the query asks for something the scan index cannot honour. */
function scanWords(query, fileTypes) {
  const pdf = type => type.toLowerCase().replace(/^\./, '') === 'pdf';
  if (fileTypes?.length && !fileTypes.some(pdf)) return [];
  const { words, filters } = queryParts(query) || { words: [], filters: new Map() };
  const onlyPdf = [...filters].every(([key, values]) => key === 'filetype'
    && values.some(value => pdf(value.replace(/^[^:=]*[:=]\s*/, '').replace(/"/g, ''))));
  return onlyPdf ? words : [];
}

/**
 * Search for files
 */
async function searchFiles(accessToken, params) {
  const {
    query,
    searchScope,
    scope,
    fileTypes,
    maxResults = 25
  } = params;
  // searchScope takes priority over scope; default to 'all' to include SharePoint
  const effectiveScope = searchScope || (scope === 'anonymous' || scope === 'organization' || scope === 'users' ? 'all' : scope) || 'all';
  
  if (!query) {
    return {
      content: [{ 
        type: "text", 
        text: "Missing required parameter: query" 
      }]
    };
  }
  
  const typeFilter = fileTypes && fileTypes.length > 0
    ? ` AND (${fileTypes.map(type => `filetype:${type}`).join(' OR ')})`
    : '';
  const searchQuery = `${query}${typeFilter}`;
  
  const endpoint = effectiveScope === 'me'
    ? `/me/drive/search(q='${encodeURIComponent(searchQuery)}')`
    : `/search/query`;

  // Graph caps a single /search/query request well below what callers ask for,
  // and returns the first hitsContainer only. Issuing one request and reporting
  // its length as the answer silently truncated: a folder of 51 PDFs came back
  // as 20 with nothing to indicate the other 31 existed. Page until the caller's
  // maxResults is satisfied or Graph says there is no more.
  const PAGE_SIZE = 25;
  const items = [];
  let reportedTotal = null;
  let moreAvailable = false;

  if (effectiveScope === 'me') {
    // /me/drive/search pages with @odata.nextLink, an absolute URL.
    let next = null;
    do {
      const response = next
        ? await callGraphAPI(accessToken, 'GET', next)
        : await callGraphAPI(accessToken, 'GET', endpoint, null, { $top: Math.min(PAGE_SIZE, maxResults) });
      const batch = response.value || [];
      items.push(...batch);
      next = response['@odata.nextLink'] || null;
      if (batch.length === 0) break;
    } while (next && items.length < maxResults);
    moreAvailable = Boolean(next) && items.length >= maxResults;
  } else {
    let from = 0;
    for (;;) {
      const response = await callGraphAPI(accessToken, 'POST', endpoint, {
        requests: [{
          entityTypes: ['driveItem'],
          query: { queryString: searchQuery },
          from,
          size: Math.min(PAGE_SIZE, maxResults - items.length)
        }]
      }, {});

      const container = response.value?.[0]?.hitsContainers?.[0];
      const batch = container?.hits || [];
      if (reportedTotal === null && typeof container?.total === 'number') {
        reportedTotal = container.total;
      }
      moreAvailable = Boolean(container?.moreResultsAvailable);
      items.push(...batch);

      if (batch.length === 0 || !moreAvailable || items.length >= maxResults) break;
      from += batch.length;
    }
  }

  const anyWord = effectiveScope !== 'me' && items.length < Math.min(ANY_WORD_BELOW, maxResults) && anyWordQuery(query);
  let looser = [];
  let looserNote = '';
  if (anyWord) {
    try {
      const response = await callGraphAPI(accessToken, 'POST', endpoint, {
        requests: [{
          entityTypes: ['driveItem'],
          query: { queryString: `${anyWord}${typeFilter}` },
          from: 0,
          size: PAGE_SIZE
        }]
      }, {});
      const exact = new Set(items.map(item => item.resource.id));
      looser = (response.value?.[0]?.hitsContainers?.[0]?.hits || [])
        .filter(hit => !exact.has(hit.resource.id))
        .slice(0, maxResults - items.length);
    } catch (error) {
      looserNote = `\n\nThe any-word retry failed: ${error.message}`; // the exact answer stands
    }
  }

  const scans = effectiveScope === 'me' ? { files: [], note: '' }
    : await searchScans(accessToken, scanWords(query, fileTypes),
      new Set([...items, ...looser].map(item => item.resource.id)), maxResults);

  if (items.length === 0 && looser.length === 0 && scans.files.length === 0) {
    return {
      content: [{ type: "text", text: `No files found matching your search.${looserNote}${scans.note}` }]
    };
  }

  const shown = items.slice(0, maxResults);
  const truncated = moreAvailable || (reportedTotal !== null && reportedTotal > shown.length);

  const describe = (item, index) => {
    const file = effectiveScope === 'me' ? item : item.resource;
    const driveInfo = file.parentReference?.driveId
      ? `\n   DriveID: ${file.parentReference.driveId}`
      : '';
    return `${index + 1}. ${file.name}
   Path: ${file.parentReference?.path || 'N/A'}
   WebURL: ${file.webUrl || 'N/A'}
   Modified: ${new Date(file.lastModifiedDateTime).toLocaleString()}
   ID: ${file.id}${driveInfo}`;
  };
  const scanResults = scans.files.length
    ? `\n\nScanned PDFs holding the words as pictures (read by machine, so check the page before relying on it):\n\n`
      + scans.files.map(({ file, page, excerpt, copies }, index) =>
        `${describe({ resource: file }, shown.length + looser.length + index)}
   Page ${page}: "${excerpt}"${copies > 1 ? `\n   Identical copies: ${copies - 1} more` : ''}`).join('\n\n')
    : '';
  const results = shown.map(describe).join('\n\n');
  const looserResults = looser.length
    ? `\n\nFiles matching only some of the words (best first; ${shown.length ? 'in addition to the above' : 'no file matches all of them'}):\n\n`
      + looser.map((item, index) => describe(item, shown.length + index)).join('\n\n')
    : '';

  // State the total when Graph gives one, and never let a truncated list read
  // as the complete set -- that is what made 51 PDFs look like 20.
  const header = reportedTotal !== null && reportedTotal > shown.length
    ? `Showing ${shown.length} of ${reportedTotal} matching files`
    : `Found ${shown.length} files`;
  const note = truncated
    ? `\n\nTRUNCATED: more matches exist than are shown. Raise maxResults (currently ${maxResults}) or narrow the query.`
    : '';

  return {
    content: [{
      type: "text",
      text: `${header}${shown.length ? `:\n\n${results}` : ' matching every word.'}${note}${looserResults}${looserNote}${scanResults}${scans.note}\n\nSource: Microsoft Search index (asynchronously crawled); recent changes and timestamps may lag. Use operation "list" on a known folder to check its current contents.`
    }]
  };
}

/**
 * Move a file or folder
 */
async function moveFile(accessToken, params) {
  const { fileId, destinationId, newName, driveId } = params;

  if (!fileId) {
    return {
      content: [{ type: "text", text: "Missing required parameter: fileId" }]
    };
  }

  // A rename is a move that changes only the name. Demanding a destination for one forces the
  // caller to look up the folder the item is already in, and to pass it back unchanged.
  if (!destinationId && !newName) {
    return {
      content: [{
        type: "text",
        text: "Nothing to do: pass destinationId to move the item, newName to rename it, or both."
      }]
    };
  }

  const body = {};

  if (destinationId) {
    body.parentReference = { id: destinationId };
  }

  if (newName) {
    body.name = newName;
  }

  const response = await callGraphAPI(
    accessToken,
    'PATCH',
    driveItemEndpoint(fileId, driveId),
    body
  );
  
  return {
    content: [{ 
      type: "text", 
      text: `File ${destinationId ? "moved" : "renamed"} successfully!\nNew location: ${response.parentReference?.path ?? ""}/${response.name}`
    }]
  };
}

/**
 * Copy a file or folder
 */
async function copyFile(accessToken, params) {
  const { fileId, destinationId, newName, driveId } = params;

  if (!fileId || !destinationId) {
    return {
      content: [{
        type: "text",
        text: "Missing required parameters: fileId and destinationId"
      }]
    };
  }

  const body = {
    parentReference: {
      id: destinationId
    }
  };

  if (newName) {
    body.name = newName;
  }

  // Copy operation returns a monitor URL
  const response = await callGraphAPI(
    accessToken,
    'POST',
    `${driveItemEndpoint(fileId, driveId)}/copy`,
    body
  );
  
  return {
    content: [{ 
      type: "text", 
      text: `Copy operation initiated. The file will be copied in the background.\nYou can monitor the operation if needed.` 
    }]
  };
}

/**
 * Create a folder
 */
async function createFolder(accessToken, params) {
  const { name, parentId, parentPath = '/', driveId } = params;
  
  if (!name) {
    return {
      content: [{ 
        type: "text", 
        text: "Missing required parameter: name" 
      }]
    };
  }
  
  const endpoint = parentId
    ? `${driveParentEndpoint(parentId, driveId)}/children`
    : `${driveParentPathEndpoint(parentPath, driveId)}/children`;
  
  const body = {
    name: name,
    folder: {},
    '@microsoft.graph.conflictBehavior': 'rename'
  };
  
  const response = await callGraphAPI(
    accessToken,
    'POST',
    endpoint,
    body
  );
  
  return {
    content: [{ 
      type: "text", 
      text: `Folder created successfully!\nName: ${response.name}\nID: ${response.id}\nPath: ${response.parentReference.path}/${response.name}`
    }]
  };
}

// Export consolidated tool
const filesTools = [
  {
    name: "files",
    description: "Manage OneDrive and SharePoint files: list, get, upload, download, cleanup_download, delete, share, search, move, copy, create_folder",
    inputSchema: {
      type: "object",
      properties: {
        operation: { 
          type: "string", 
          enum: ["list", "get", "upload", "download", "cleanup_download", "delete", "share", "search", "move", "copy", "create_folder"],
          description: "The operation to perform" 
        },
        // Common parameters
        fileId: { type: "string", description: "File or folder ID" },
        path: { type: "string", description: "File path (alternative to fileId, or local temp path for cleanup_download)" },
        // List parameters
        siteId: { type: "string", description: "SharePoint site ID" },
        driveId: { type: "string", description: "Drive ID (required for SharePoint files; returned by search as DriveID)" },
        folderId: { type: "string", description: "Folder ID to list contents" },
        // Upload parameters
        fileName: { type: "string", description: "Name for uploaded file" },
        content: { type: "string", description: "File content to upload" },
        contentBase64: { type: "string", description: "Strict RFC 4648 base64 for binary file content; mutually exclusive with content" },
        parentPath: { type: "string", description: "Parent folder path" },
        parentId: { type: "string", description: "Parent folder ID" },
        controlPurpose: { type: "string", enum: ["review", "issue"], description: "The purpose an upload is checked at for a house deliverable (default issue, as upload_to_sharepoint)" },
        conflictBehavior: { 
          type: "string", 
          enum: ["rename", "replace", "fail"],
          description: "How to handle naming conflicts" 
        },
        // Share parameters
        type: { 
          type: "string", 
          enum: ["view", "edit", "embed"],
          description: "Share permission type" 
        },
        scope: { 
          type: "string", 
          enum: ["anonymous", "organization", "users"],
          description: "Share scope" 
        },
        password: { type: "string", description: "Password for shared link" },
        expirationDateTime: { type: "string", description: "Expiration for shared link" },
        recipients: { 
          type: "array", 
          items: { type: "string" },
          description: "Email addresses to share with" 
        },
        // Search parameters
        query: { type: "string", description: "Search query" },
        searchScope: {
          type: "string",
          enum: ["me", "sites", "all"],
          description: "Search scope: 'me' (OneDrive only), 'sites' (SharePoint only), 'all' (both). Default: 'all'"
        },
        fileTypes: { 
          type: "array", 
          items: { type: "string" },
          description: "File types to filter (e.g., ['docx', 'pdf'])" 
        },
        // Move/Copy parameters
        destinationId: { type: "string", description: "Destination folder ID" },
        newName: { type: "string", description: "New name for file/folder" },
        // Create folder parameters
        name: { type: "string", description: "Folder name" },
        // General parameters
        maxResults: { type: "number", description: "Maximum number of results" }
      },
      // An unknown property used to be accepted and ignored. Passing `itemId`
      // where `folderId` was meant therefore did not fail -- the list fell back
      // to the drive root and returned a plausible listing of the wrong folder,
      // which reads as "that folder is empty" or "the file is not there". A
      // caller cannot distinguish that from a real answer, and it is what sent
      // the original #35 investigation after a tool bug that did not exist.
      additionalProperties: false,
      required: ["operation"]
    },
    handler: safeTool('files', handleFiles)
  },
  {
    name: "files_map_sharepoint_path",
    description: "Map SharePoint webUrl to local sync path",
    inputSchema: {
      type: "object",
      properties: {
        webUrl: { 
          type: "string", 
          description: "SharePoint web URL to map to local sync path" 
        }
      },
      required: ["webUrl"]
    },
    handler: async (args) => {
      const { webUrl } = args;
      
      if (!webUrl) {
        return {
          content: [{
            type: "text",
            text: "Error: webUrl is required"
          }]
        };
      }
      
      // Base sync path from environment variable or config
      const baseSyncPath = process.env.SHAREPOINT_SYNC_PATH || config.SHAREPOINT_SYNC_PATH;
      
      try {
        // Parse URL and extract path components
        const url = new URL(webUrl);
        const pathParts = decodeURIComponent(url.pathname).split('/').filter(p => p);
        
        // Find the site name and document library
        let siteName = '';
        let docLibraryIndex = -1;
        let pathAfterDocLib = [];
        
        // Look for pattern: /sites/[site-name]/[document-library]/...
        const sitesIndex = pathParts.findIndex(p => p === 'sites');
        if (sitesIndex !== -1 && sitesIndex + 1 < pathParts.length) {
          siteName = pathParts[sitesIndex + 1];
          
          // Find document library (usually "Shared Documents" or similar)
          for (let i = sitesIndex + 2; i < pathParts.length; i++) {
            if (pathParts[i].includes('Documents') || pathParts[i] === 'Shared') {
              docLibraryIndex = i;
              // Skip the library name itself, get the path after it
              pathAfterDocLib = pathParts.slice(i + 1);
              break;
            }
          }
        }
        
        // If we couldn't find the document library, try a simpler approach
        if (docLibraryIndex === -1) {
          // Look for any "Documents" in the path
          for (let i = 0; i < pathParts.length; i++) {
            if (pathParts[i].includes('Documents')) {
              docLibraryIndex = i;
              pathAfterDocLib = pathParts.slice(i + 1);
              break;
            }
          }
        }
        
        // Transform the site name for local folder
        let localSiteFolderName = '';
        if (siteName) {
          // Transform SharePoint site name to local folder name
          // Examples:
          // "Intema-UASBInternals" -> "Intema - UASB Internals - Documents"
          // "ChemfieldCellulosePvtLtd" -> "Chemfield Cellulose Pvt Ltd - Documents"
          // "CBGMeerut" -> "CBG Meerut - Documents"
          // "Proposals" -> "Proposals - Documents"
          // "ProjectName-SubProject" -> "Project Name - Sub Project - Documents"
          
          // Replace hyphens with spaces and add proper formatting
          localSiteFolderName = siteName
            .replace(/([a-z])([A-Z])/g, '$1 $2') // Add space between camelCase
            .replace(/([A-Z]+)([A-Z][a-z])/g, '$1 $2') // Add space between consecutive caps and following word
            .replace(/(Pvt|Ltd|LLC|Inc|Corp)([A-Z])/g, '$1 $2') // Add space after common abbreviations
            .replace(/-/g, ' - ') // Replace hyphens with space-hyphen-space
            .replace(/\s+/g, ' ') // Clean up multiple spaces
            .trim();
          
          // Add "- Documents" suffix to ALL project folders
          // SharePoint sites sync locally with "- Documents" suffix
          if (!localSiteFolderName.endsWith('- Documents') && !localSiteFolderName.endsWith('Documents')) {
            localSiteFolderName += ' - Documents';
          }
        }
        
        // Build the complete local path
        const pathComponents = [];
        
        // Add the transformed site folder if we have one
        if (localSiteFolderName) {
          pathComponents.push(localSiteFolderName);
        }
        
        // Add the rest of the path
        pathComponents.push(...pathAfterDocLib);
        
        // Construct the local path using Windows path separator
        const path = require('path');
        const localPath = pathComponents.length > 0 
          ? path.join(baseSyncPath, ...pathComponents)
          : baseSyncPath;
        
        // Also provide WSL path for Linux-based tools
        const wslPath = localPath.replace(/^C:\\/, '/mnt/c/').replace(/\\/g, '/');
        
        // Also provide symlink path for subagent use
        const symlinkPath = pathComponents.length > 0
          ? `${config.SHAREPOINT_SYMLINK_PATH}/${pathComponents.join('/')}`
          : config.SHAREPOINT_SYMLINK_PATH;
        
        // Every path above is a guess: the site-name transform is a pile of
        // regex heuristics and nothing has looked at the filesystem. Reporting
        // "mapped successfully" for a path that does not exist sends the caller
        // to read a file that was never there, and the read failure then reads
        // as "the document is missing" rather than "this host has no sync".
        const pathExists = (p) => {
          try {
            return fs.existsSync(p);
          } catch {
            return false;
          }
        };

        const candidates = [
          { label: 'Windows path', value: localPath },
          { label: 'WSL/Linux path', value: wslPath },
          { label: 'Symlink path (for subagent)', value: symlinkPath }
        ].map(c => ({ ...c, exists: pathExists(c.value) }));

        const verified = candidates.filter(c => c.exists);
        const rootPresent = pathExists(baseSyncPath) || pathExists(config.SHAREPOINT_SYMLINK_PATH);
        const render = candidates
          .map(c => `${c.exists ? '[verified]' : '[not found]'} ${c.label}:\n${c.value}`)
          .join('\n\n');

        if (verified.length > 0) {
          return {
            content: [{
              type: "text",
              text: `SharePoint URL mapped to an existing local path:\n\nSharePoint: ${webUrl}\n\n${render}`
            }]
          };
        }

        const cause = rootPresent
          ? 'A sync root exists, but nothing was found at the mapped location. The site-name transform is heuristic and is the likely culprit.'
          : `No local sync root exists on this host (checked ${baseSyncPath} and ${config.SHAREPOINT_SYMLINK_PATH}). These files are not synced to this machine.`;

        return {
          content: [{
            type: "text",
            text: `SharePoint URL could NOT be mapped to a local path.\n\n${cause}\n\nDo not read the paths below - none of them exist. Use the Graph API instead: files { operation: "search" } to locate the item, then files { operation: "download", driveId, fileId } to fetch its content to a local temp file.\n\nSharePoint: ${webUrl}\n\nUnverified candidates:\n\n${render}`
          }]
        };
      } catch (error) {
        return {
          content: [{
            type: "text",
            text: `Error mapping SharePoint URL: ${error.message}`
          }]
        };
      }
    }
  }
];

module.exports = { filesTools, driveParentPathEndpoint };
