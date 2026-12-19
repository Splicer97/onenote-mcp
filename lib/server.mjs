import { createHash } from 'node:crypto';
import fs from 'node:fs/promises';
import path from 'node:path';
import { McpServer } from '@modelcontextprotocol/sdk/server/mcp.js';
import { JSDOM } from 'jsdom';
import { z } from 'zod';
import { attachResources, blockPreview, composeBody, extractBlocks, PANELS, sniffImageType, sourceLinesHtml, THEMES, verifyFiles, verifyText } from './compose.mjs';
import { ACCESS_WRITE_ALL, ACCESS_WRITE_SECTION } from './config.mjs';
import { buildPageXhtml, CONTENT_FORMATS, expandSelfClosingTags, htmlToMarkdown, htmlToSearchText, toXhtmlFragment } from './convert.mjs';
import { createGraph, encodeId, GRAPH_ORIGIN } from './graph.mjs';
import { createSectionGuard, sameName, SECTIONS_QUERY, WriteDeniedError } from './guard.mjs';

export const SERVER_VERSION = '0.6.0';
export const READ_TOOLS = Object.freeze(['authStatus', 'authenticate', 'listNotebooks', 'listSections', 'listPages', 'getPage', 'searchPages']);
export const WRITE_TOOLS = Object.freeze(['createPage', 'composePage', 'appendToPage', 'updatePage', 'deletePage']);

const PAGE_FIELDS = 'id,title,createdDateTime,lastModifiedDateTime,links';
const PARENTS = 'parentSection($select=id,displayName),parentNotebook($select=id,displayName)';
const UPDATE_TARGET = /^(body|title|#?[A-Za-z0-9:{}._-]{1,200})$/;
const MAX_SOURCES = 20;
// OneNote API error codes.
const ENCRYPTED_SECTION = '20185';
const TOO_MANY_SECTIONS = '20266';

const READ = Object.freeze({ readOnlyHint: true, openWorldHint: true });

// Microsoft Graph accepts 6 data parts per new page, including the page HTML, and 4 MB per request.
const MAX_UPLOADS = 5;
const MAX_REQUEST_BYTES = 4 * 1024 * 1024;
const MAX_BODY_CHARS = 1_000_000;
const UPLOAD_NAME = /^[A-Za-z0-9]{1,64}$/;
const MIME_TYPE = /^[\w.+-]+\/[\w.+-]+$/;

const sha256 = (bytes) => createHash('sha256').update(bytes).digest('hex');
const megabytes = (bytes) => `${(bytes / (1024 * 1024)).toFixed(1)} MB`;

function isInside(file, folder) {
  const relative = path.relative(folder, file);
  return relative === '' || (!relative.startsWith('..') && !path.isAbsolute(relative));
}

// A file's identity is its volume plus its file ID, which no spelling of its path can change.
async function fileIdentity(target) {
  try {
    const stat = await fs.stat(target, { bigint: true });
    return stat.ino === 0n ? null : `${stat.dev}:${stat.ino}`;
  } catch {
    return null;
  }
}

/** The token-cache folder, with the identities of the folder and of everything directly in it. */
async function tokenCacheFolder(cacheFile) {
  const folder = path.dirname(cacheFile);
  const real = await fs.realpath(folder).catch(() => path.resolve(folder));
  const entries = await fs.readdir(real).catch(() => []);
  const identities = await Promise.all([real, ...entries.map((entry) => path.join(real, entry))].map(fileIdentity));
  return { folder: real, identities: new Set(identities.filter(Boolean)) };
}

// Comparing paths is not enough: a UNC path, a mapped or substituted drive or a hard link also leads there.
async function isInTokenCache(file, cache) {
  if (isInside(file, cache.folder)) return true;
  for (let current = file; ; current = path.dirname(current)) {
    if (cache.identities.has(await fileIdentity(current))) return true;
    if (path.dirname(current) === current) return false;
  }
}

// Last line of defence where a path hides which file it leads to: an MSAL token cache is JSON with these keys.
function looksLikeTokenCache(bytes) {
  try {
    const data = JSON.parse(bytes.toString('utf8').replace(/^\uFEFF/, ''));
    return data !== null && typeof data === 'object' && 'RefreshToken' in data && 'AccessToken' in data;
  } catch {
    return false;
  }
}

async function readLocalFile(filePath, label, cache) {
  if (!path.isAbsolute(filePath)) throw new Error(`${label}: give an absolute path, not ${JSON.stringify(filePath)}.`);
  let real;
  try {
    real = await fs.realpath(filePath);
  } catch {
    throw new Error(`${label}: no such file: ${filePath}`);
  }
  if (await isInTokenCache(real, cache)) throw new Error(`${label}: files in the OneNote token-cache folder can't be uploaded.`);
  const stat = await fs.stat(real);
  if (!stat.isFile()) throw new Error(`${label}: not a file: ${filePath}`);
  if (stat.size > MAX_REQUEST_BYTES) {
    throw new Error(`${label}: ${filePath} is ${megabytes(stat.size)}; Microsoft Graph accepts at most 4 MB per request.`);
  }
  const bytes = await fs.readFile(real);
  if (looksLikeTokenCache(bytes)) throw new Error(`${label}: ${filePath} looks like a sign-in token cache and can't be uploaded.`);
  return bytes;
}

async function readBodyFile(filePath, cache) {
  const bytes = await readLocalFile(filePath, 'contentFile', cache);
  let text;
  try {
    text = new TextDecoder('utf-8', { fatal: true }).decode(bytes);
  } catch {
    throw new Error(`contentFile: ${filePath} is not UTF-8 text.`);
  }
  if (text.length > MAX_BODY_CHARS) throw new Error(`contentFile: ${filePath} has ${text.length} characters; the limit is ${MAX_BODY_CHARS}.`);
  return text;
}

/** The uploads a page body refers to as "name:<part>": how each is used, and the type an <object> declares. */
function uploadReferences(bodyXhtml) {
  const { document } = new JSDOM(`<!DOCTYPE html><html><body>${expandSelfClosingTags(bodyXhtml)}</body></html>`).window;
  const references = new Map();
  const add = (value, use, type) => {
    const reference = (value ?? '').trim();
    if (!reference.startsWith('name:')) return;
    const name = reference.slice('name:'.length);
    if (!UPLOAD_NAME.test(name)) throw new Error(`Invalid file reference ${JSON.stringify(reference)}: use "name:" plus letters and digits.`);
    const entry = references.get(name) ?? { uses: new Set(), type: null };
    entry.uses.add(use);
    entry.type ??= type || null;
    references.set(name, entry);
  };
  for (const image of document.querySelectorAll('img')) {
    add(image.getAttribute('src'), 'image');
    add(image.getAttribute('data-render-src'), 'render');
  }
  for (const attachment of document.querySelectorAll('object')) {
    add(attachment.getAttribute('data'), 'attachment', attachment.getAttribute('type'));
  }
  return references;
}

/** Reads the local files a new page uploads and checks them against the body and Microsoft Graph's limits. */
async function loadUploads({ files, title, bodyXhtml, cache }) {
  const references = uploadReferences(bodyXhtml);
  const names = files.map((file) => file.name);
  // The page HTML itself travels as the part named "Presentation".
  if (names.some((name) => name.toLowerCase() === 'presentation')) throw new Error('files: the name "Presentation" is reserved for the page itself.');
  const repeated = names.find((name, index) => names.indexOf(name) !== index);
  if (repeated) throw new Error(`files lists "${repeated}" more than once.`);
  const missing = [...references.keys()].filter((name) => !names.includes(name));
  if (missing.length) throw new Error(`The body refers to ${missing.map((name) => `name:${name}`).join(', ')}, but files has no such entry.`);
  const unused = names.filter((name) => !references.has(name));
  if (unused.length) {
    throw new Error(`Not referenced in the body: ${unused.join(', ')}. Refer to each file as "name:<name>" in an <img> or <object>.`);
  }

  const parts = [];
  for (const file of files) {
    const { uses, type } = references.get(file.name);
    const bytes = await readLocalFile(file.path, `files "${file.name}"`, cache);
    if (!bytes.length) throw new Error(`files "${file.name}": ${file.path} is empty.`);
    const detected = sniffImageType(bytes) ?? (bytes.subarray(0, 5).toString('latin1') === '%PDF-' ? 'application/pdf' : null);
    const contentType =
      [file.contentType, detected, type].map((value) => (value ?? '').split(';')[0].trim().toLowerCase()).find((value) => MIME_TYPE.test(value)) ??
      'application/octet-stream';
    if (uses.has('image') && !contentType.startsWith('image/')) {
      throw new Error(
        `files "${file.name}" is shown with <img src> but is ${contentType}, not an image. ` +
          'Attach it with <object>, or show a PDF with <img data-render-src>.',
      );
    }
    // A file used only with data-render-src is turned into images and not kept on the page.
    parts.push({ name: file.name, contentType, bytes, sha256: sha256(bytes), stored: uses.has('image') || uses.has('attachment') });
  }
  const size = parts.reduce((sum, part) => sum + part.bytes.length + 256, Buffer.byteLength(buildPageXhtml(title, bodyXhtml)) + 256);
  if (size > MAX_REQUEST_BYTES) {
    throw new Error(`The page and its files come to ${megabytes(size)}; Microsoft Graph accepts at most 4 MB per request. Spread the files over several pages.`);
  }
  return parts;
}

function ok(data) {
  return { content: [{ type: 'text', text: typeof data === 'string' ? data : JSON.stringify(data, null, 2) }] };
}

function safe(handler) {
  return async (...args) => {
    try {
      return await handler(...args);
    } catch (error) {
      return { isError: true, content: [{ type: 'text', text: error?.message ?? String(error) }] };
    }
  };
}

function odataString(value) {
  return `'${String(value).replace(/'/g, "''")}'`;
}

function summarizePage(page) {
  return {
    id: page.id,
    title: page.title,
    notebook: page.parentNotebook?.displayName,
    section: page.parentSection?.displayName,
    sectionId: page.parentSection?.id,
    level: page.level,
    order: page.order,
    created: page.createdDateTime,
    lastModified: page.lastModifiedDateTime,
  };
}

/** Builds the OneNote MCP server. Write tools are registered only in a write mode. */
export function createOneNoteServer({ config, auth, fetchImpl, sleep }) {
  const pause = sleep ?? ((ms) => new Promise((resolve) => setTimeout(resolve, ms)));
  const writeAll = config.mode === ACCESS_WRITE_ALL;
  const writable = writeAll || config.mode === ACCESS_WRITE_SECTION;
  const { reader, writer } = createGraph({ getToken: () => auth.getAccessToken(), fetchImpl, allowWrites: writable });
  const guard = writable
    ? createSectionGuard({ reader, writer, sectionName: config.writeSection, notebookName: config.writeNotebook })
    : null;
  const writeScope = writeAll ? 'any accessible section' : writable
    ? `the "${config.writeSection}" section${config.writeNotebook ? ` of notebook "${config.writeNotebook}"` : ''}`
    : null;
  const accessText = writable
    ? `Read access to all notebooks; write access only to ${writeScope}.`
    : 'Read-only: this server cannot create, change or delete anything in OneNote.';

  const server = new McpServer(
    { name: 'onenote', version: SERVER_VERSION },
    { instructions: `Personal OneNote (Microsoft account). ${accessText}` },
  );

  async function writableSectionId() {
    if (!guard?.resolveSection) return null;
    try {
      return (await guard.resolveSection()).id;
    } catch {
      return null;
    }
  }

  async function findSections({ sectionId, sectionName, notebookName }) {
    const sections = await reader.getAll(SECTIONS_QUERY);
    return sections.filter(
      (s) =>
        (!sectionId || s.id === sectionId) &&
        (!sectionName || sameName(s.displayName, sectionName)) &&
        (!notebookName || sameName(s.parentNotebook?.displayName, notebookName)),
    );
  }

  // A new page can take a few seconds before Graph returns it.
  async function verifyNewPage(pageId, used, parts) {
    if (!pageId) return { ok: false, error: 'Graph returned no page ID.' };
    for (let attempt = 1; ; attempt++) {
      try {
        const html = await reader.getText(`/me/onenote/pages/${encodeId(pageId, 'pageId')}/content`);
        const text = verifyText(used, html);
        const files = await verifyFiles(html, parts, (url) => reader.getBinary(url));
        return { ok: text.ok && files.ok, mismatchedBlocks: text.mismatched, images: files.images, attachments: files.attachments };
      } catch (error) {
        if (error.status !== 404 || attempt >= 8) return { ok: false, error: error.message };
        await pause(2500);
      }
    }
  }

  // Reads a new page back and checks that every uploaded image and attachment is on it byte for byte.
  async function verifyUploads(pageId, parts) {
    if (!pageId) return { ok: false, error: 'Graph returned no page ID.' };
    for (let attempt = 1; ; attempt++) {
      try {
        const html = await reader.getText(`/me/onenote/pages/${encodeId(pageId, 'pageId')}/content`);
        const { document } = new JSDOM(expandSelfClosingTags(html)).window;
        const urls = new Set([
          ...[...document.querySelectorAll('img')].map((image) => image.getAttribute('data-fullres-src') || image.getAttribute('src')),
          ...[...document.querySelectorAll('object')].map((attachment) => attachment.getAttribute('data')),
        ]);
        const onPage = new Set();
        for (const url of urls) {
          if (url?.startsWith(`${GRAPH_ORIGIN}/`)) onPage.add(sha256((await reader.getBinary(url)).bytes));
        }
        const files = parts.map((part) => ({
          name: part.name,
          bytes: part.bytes.length,
          sha256: part.sha256,
          onPage: part.stored ? onPage.has(part.sha256) : null,
        }));
        return { ok: files.every((file) => file.onPage !== false), files };
      } catch (error) {
        if (error.status !== 404 || attempt >= 8) return { ok: false, error: error.message };
        await pause(2500);
      }
    }
  }

  server.registerTool(
    'authStatus',
    {
      title: 'OneNote sign-in and access status',
      description: `Show the signed-in personal Microsoft account and what this server may change. ${accessText}`,
      annotations: READ,
    },
    safe(async () => {
      const status = { access: config.mode, writableScope: writeScope, warnings: config.warnings, ...(await auth.status()) };
      if (status.signedIn) {
        try {
          const me = await reader.get('/me?$select=displayName,userPrincipalName');
          status.profile = { displayName: me.displayName, userPrincipalName: me.userPrincipalName };
        } catch (error) {
          status.profileError = error.message;
        }
        if (guard?.resolveSection) {
          try {
            status.writeTarget = await guard.resolveSection();
          } catch (error) {
            status.writeTargetError = error.message;
          }
        }
      }
      return ok(status);
    }),
  );

  server.registerTool(
    'authenticate',
    {
      title: 'Sign in to OneNote',
      description:
        'Start a device code sign-in with the PERSONAL Microsoft account (work or school accounts are rejected). ' +
        'Returns a URL and a code that the user must enter in a browser; call authStatus afterwards to confirm.',
      annotations: { readOnlyHint: false, destructiveHint: false, openWorldHint: true },
    },
    safe(async () => {
      const account = await auth.getAccount();
      if (account) {
        try {
          await auth.getAccessToken();
          return ok(`Already signed in as ${account.username} (personal Microsoft account).`);
        } catch {
          // Expired: start a new sign-in below.
        }
      }
      const prompt = await auth.startSignIn();
      return ok(
        `${prompt.message}\n\nAsk the user to open ${prompt.verificationUri}, enter the code ${prompt.userCode} and sign in ` +
          `with their PERSONAL Microsoft account before ${prompt.expiresAt}. Then call authStatus to confirm.`,
      );
    }),
  );

  server.registerTool(
    'listNotebooks',
    { title: 'List notebooks', description: 'List all OneNote notebooks.', annotations: READ },
    safe(async () => {
      const notebooks = await reader.getAll(
        '/me/onenote/notebooks?$select=id,displayName,isDefault,isShared,createdDateTime,lastModifiedDateTime',
      );
      return ok(
        notebooks.map((n) => ({
          id: n.id,
          name: n.displayName,
          isDefault: n.isDefault,
          isShared: n.isShared,
          lastModified: n.lastModifiedDateTime,
        })),
      );
    }),
  );

  server.registerTool(
    'listSections',
    {
      title: 'List sections',
      description: 'List OneNote sections (including those inside section groups), optionally for one notebook.',
      inputSchema: {
        notebookId: z.string().optional().describe('Only sections of this notebook ID.'),
        notebookName: z.string().optional().describe('Only sections of the notebook with this name.'),
      },
      annotations: READ,
    },
    safe(async ({ notebookId, notebookName }) => {
      const [sections, writableId] = await Promise.all([reader.getAll(SECTIONS_QUERY), writableSectionId()]);
      const result = sections
        .filter(
          (s) =>
            (!notebookId || s.parentNotebook?.id === notebookId) &&
            (!notebookName || sameName(s.parentNotebook?.displayName, notebookName)),
        )
        .map((s) => ({
          id: s.id,
          name: s.displayName,
          notebook: s.parentNotebook?.displayName,
          notebookId: s.parentNotebook?.id,
          sectionGroup: s.parentSectionGroup?.displayName,
          isDefault: s.isDefault,
          lastModified: s.lastModifiedDateTime,
          ...(writable ? { writable: writeAll || s.id === writableId } : {}),
        }));
      return ok(result);
    }),
  );

  server.registerTool(
    'listPages',
    {
      title: 'List pages in a section',
      description: 'List the pages of one section, by section ID or by section name (plus notebook name if the name is not unique).',
      inputSchema: {
        sectionId: z.string().optional().describe('Section ID (preferred).'),
        sectionName: z.string().optional().describe('Section name, used when sectionId is not given.'),
        notebookName: z.string().optional().describe('Notebook name, to disambiguate sectionName.'),
        top: z.number().int().min(1).max(1000).optional().describe('Maximum pages to return (default 200).'),
      },
      annotations: READ,
    },
    safe(async ({ sectionId, sectionName, notebookName, top = 200 }) => {
      if (!sectionId && !sectionName) throw new Error('Provide sectionId or sectionName.');
      const matches = await findSections({ sectionId, sectionName, notebookName });
      if (matches.length === 0) throw new Error('No matching section found. Use listSections to see section names and IDs.');
      if (matches.length > 1) {
        const options = matches.map((s) => `${s.parentNotebook?.displayName} / ${s.displayName}: ${s.id}`).join('\n');
        throw new Error(`Several sections match; pass sectionId or notebookName:\n${options}`);
      }
      const [section] = matches;
      const pages = await reader.getAll(
        `/me/onenote/sections/${encodeId(section.id, 'sectionId')}/pages?$select=id,title,createdDateTime,lastModifiedDateTime,level,order&pagelevel=true&$top=100`,
        { max: top },
      );
      pages.sort((a, b) => (a.order ?? 0) - (b.order ?? 0));
      return ok({
        notebook: section.parentNotebook?.displayName,
        section: section.displayName,
        sectionId: section.id,
        pages: pages.map(summarizePage),
      });
    }),
  );

  server.registerTool(
    'getPage',
    {
      title: 'Read a page',
      description:
        'Read one page by ID. format "markdown" (default) is best for reading; "html" returns the raw OneNote HTML ' +
        'with element IDs, which updatePage can target; "blocks" lists numbered blocks and a blocksVersion for composePage.',
      inputSchema: {
        pageId: z.string().describe('Page ID from listPages or searchPages.'),
        format: z.enum(['markdown', 'html', 'blocks']).optional().describe('Output format (default markdown).'),
        maxChars: z.number().int().min(1000).max(500000).optional().describe('Truncate the body after this many characters (default 60000).'),
      },
      annotations: READ,
    },
    safe(async ({ pageId, format = 'markdown', maxChars = 60000 }) => {
      const id = encodeId(pageId, 'pageId');
      const [meta, html] = await Promise.all([
        reader.get(`/me/onenote/pages/${id}?$select=${PAGE_FIELDS}&$expand=${PARENTS}`),
        reader.getText(`/me/onenote/pages/${id}/content${format === 'html' ? '?includeIDs=true' : ''}`),
      ]);
      let body;
      let blockInfo = {};
      if (format === 'blocks') {
        const { blocks, version } = extractBlocks(html);
        blockInfo = { blocksVersion: version, blockCount: blocks.length };
        body = blocks.map((block) => `[${block.ref}] ${block.type}: ${blockPreview(block)}`).join('\n');
      } else {
        body = format === 'html' ? html : htmlToMarkdown(html);
      }
      if (body.length > maxChars) {
        body = `${body.slice(0, maxChars)}\n\n[truncated: ${body.length - maxChars} more characters; raise maxChars to read more]`;
      }
      const header = {
        ...summarizePage(meta),
        webUrl: meta.links?.oneNoteWebUrl?.href,
        ...blockInfo,
        ...(writable ? { writable: writeAll || meta.parentSection?.id === (await writableSectionId()) } : {}),
      };
      return ok(`${JSON.stringify(header, null, 2)}\n\n---\n\n${body}`);
    }),
  );

  server.registerTool(
    'searchPages',
    {
      title: 'Search OneNote pages',
      description: 'Find pages by title or body text, optionally within a notebook or section. Use content or both to search inside pages.',
      inputSchema: {
        query: z.string().trim().min(1).describe('Case-insensitive text to search for.'),
        matchIn: z.enum(['title', 'content', 'both']).optional().describe('Where to search (default title).'),
        scanLimit: z.number().int().min(1).max(500).optional().describe('Maximum candidate pages for content search (default 100).'),
        notebookName: z.string().optional().describe('Only search this notebook.'),
        sectionName: z.string().optional().describe('Only search sections with this name.'),
        top: z.number().int().min(1).max(500).optional().describe('Maximum results (default 50).'),
      },
      annotations: READ,
    },
    safe(async ({ query, notebookName, sectionName, top = 50, matchIn = 'title', scanLimit = 100 }) => {
      const searchContent = matchIn !== 'title';
      const candidateLimit = searchContent ? scanLimit + 1 : top;
      const filter = encodeURIComponent(`contains(tolower(title),${odataString(query.toLowerCase())})`);
      const options = `${searchContent ? '' : `$filter=${filter}&`}$select=id,title,createdDateTime,lastModifiedDateTime&$expand=${PARENTS}&$top=100`;
      const skippedSections = [];
      const searchSections = async (sections) => {
        const found = [];
        for (const section of sections) {
          if (found.length >= candidateLimit) break;
          try {
            found.push(
              ...(await reader.getAll(`/me/onenote/sections/${encodeId(section.id, 'sectionId')}/pages?${options}`, {
                max: candidateLimit - found.length,
              })),
            );
          } catch (error) {
            if (error.code !== ENCRYPTED_SECTION) throw error;
            skippedSections.push(`${section.parentNotebook?.displayName} / ${section.displayName} (password protected)`);
          }
        }
        return found;
      };

      let pages;
      if (notebookName || sectionName) {
        pages = await searchSections(await findSections({ sectionName, notebookName }));
      } else {
        try {
          pages = await reader.getAll(`/me/onenote/pages?${options}`, { max: candidateLimit });
        } catch (error) {
          // One account-wide query fails if any section is password protected or there are too many sections.
          if (error.code !== ENCRYPTED_SECTION && error.code !== TOO_MANY_SECTIONS) throw error;
          pages = await searchSections(await findSections({}));
        }
      }
      const result = { results: [] };
      if (searchContent) {
        const needle = query.replace(/\s+/gu, ' ').toLowerCase();
        let scannedPages = 0;
        for (const page of pages.slice(0, scanLimit)) {
          if (result.results.length >= top) break;
          scannedPages++;
          if (matchIn === 'both' && page.title?.replace(/\s+/gu, ' ').toLowerCase().includes(needle)) {
            result.results.push(summarizePage(page));
            continue;
          }
          try {
            const html = await reader.getText(`/me/onenote/pages/${encodeId(page.id, 'pageId')}/content`);
            if (htmlToSearchText(html).includes(needle)) result.results.push(summarizePage(page));
          } catch (error) {
            if (error.code !== ENCRYPTED_SECTION) throw error;
            const label = `${page.parentNotebook?.displayName} / ${page.parentSection?.displayName} (password protected)`;
            if (!skippedSections.includes(label)) skippedSections.push(label);
          }
        }
        result.scannedPages = scannedPages;
        result.scanLimitReached = scannedPages === scanLimit && pages.length > scanLimit && result.results.length < top;
      } else {
        result.results = pages.slice(0, top).map(summarizePage);
      }
      if (skippedSections.length) result.skippedSections = skippedSections;
      return ok(result);
    }),
  );

  if (!guard) return server;

  const contentFormat = z.enum(CONTENT_FORMATS).optional().describe('Format of content: markdown (default), html or text.');

  server.registerTool(
    'createPage',
    {
      title: `Create a page in ${writeScope}`,
      description:
        `Create a new page. Pages can only be created in ${writeScope}; every other section is read-only. ` +
        'files uploads local files with the page as images or attachments, and the result reports whether each one ' +
        'is on the new page byte for byte (SHA-256).',
      inputSchema: {
        title: z.string().min(1).max(500).describe('Page title.'),
        content: z.string().max(MAX_BODY_CHARS).optional().describe('Page body. Give either content or contentFile.'),
        contentFile: z
          .string()
          .optional()
          .describe('Absolute path of a local UTF-8 file to use as the page body instead of content, so a prepared body is not retyped.'),
        contentFormat,
        files: z
          .array(
            z.object({
              name: z.string().regex(UPLOAD_NAME, 'Use letters and digits only.').describe('Name the body uses for this file: letters and digits only.'),
              path: z.string().describe('Absolute path of the local file.'),
              contentType: z.string().optional().describe('MIME type; by default detected from the file, or taken from the <object> that attaches it.'),
            }),
          )
          .min(1)
          .max(MAX_UPLOADS)
          .optional()
          .describe(
            `Local files to upload with the page: at most ${MAX_UPLOADS}, and 4 MB for the whole request (Microsoft Graph limits). ` +
              'The body must refer to each one as "name:<name>": <img src="name:scan" /> shows an image, ' +
              '<object data-attachment="letter.pdf" data="name:letter" type="application/pdf"></object> attaches a file, and ' +
              '<img data-render-src="name:letter" /> shows the pages of a PDF as images.',
          ),
        sectionId: writeAll
          ? z.string().describe('ID of the destination section.')
          : z.string().optional().describe(`Optional; must be the ID of ${writeScope}.`),
      },
      annotations: { readOnlyHint: false, destructiveHint: false, idempotentHint: false, openWorldHint: true },
    },
    safe(async ({ title, content, contentFile, contentFormat: format = 'markdown', files = [], sectionId }) => {
      if ((content === undefined) === (contentFile === undefined)) throw new Error('Give either content or contentFile.');
      const cache = contentFile !== undefined || files.length ? await tokenCacheFolder(config.cacheFile) : null;
      const bodyXhtml = toXhtmlFragment(contentFile === undefined ? content : await readBodyFile(contentFile, cache), format);
      const parts = await loadUploads({ files, title, bodyXhtml, cache });
      const { page, section, titleWarning } = await guard.createPage({ title, bodyXhtml, sectionId, parts });
      return ok({
        created: true,
        id: page?.id,
        title: page?.title ?? title,
        notebook: section.notebookName,
        section: section.name,
        webUrl: page?.links?.oneNoteWebUrl?.href,
        ...(titleWarning ? { titleWarning } : {}),
        ...(parts.length ? { filesUploaded: parts.length, verification: await verifyUploads(page?.id, parts) } : {}),
      });
    }),
  );

  server.registerTool(
    'composePage',
    {
      title: `Compose a page in ${writeScope} from the blocks of other pages`,
      description:
        `Create a page in ${writeScope} that copies the blocks of one source page, or merges several, verbatim into a ` +
        'new layout, for reformatting without retyping. First call getPage with format "blocks" on each source page for ' +
        'block numbers and blocksVersion. Every block must be used exactly once or listed in omit. Images and ' +
        'attachments are copied. The page starts with a line naming each source page. The result reports whether every ' +
        'copied block\'s text and every file (SHA-256) on the new page match the source. theme "developer" also ' +
        'replaces the source\'s mixed fonts, sizes, colours and emphasis with one programmer-style look.',
      inputSchema: {
        title: z.string().min(1).max(500).describe('Title of the new page.'),
        ...(writeAll ? { sectionId: z.string().describe('ID of the destination section.') } : {}),
        sourcePageId: z.string().optional().describe('ID of the page to copy blocks from. To merge several pages, use sources instead.'),
        sourceVersion: z.string().optional().describe('blocksVersion of sourcePageId from getPage with format "blocks".'),
        sources: z
          .array(
            z.object({
              pageId: z.string().describe('Page ID.'),
              version: z.string().describe('blocksVersion from getPage with format "blocks".'),
            }),
          )
          .min(1)
          .max(MAX_SOURCES)
          .optional()
          .describe(
            'Instead of sourcePageId and sourceVersion: the pages to merge, in order. With more than one, refs and omit ' +
              'name blocks as "page:block", where page is the 1-based position in this list, for example "2:5" or "2:3-7".',
          ),
        theme: z
          .enum(THEMES)
          .optional()
          .describe(
            '"original" (default) keeps each block\'s formatting. "developer" sets every block in Consolas 10.5pt with ' +
              'GitHub-style colours, dropping the source fonts, sizes, colours, highlights, bold, italic and underline ' +
              '(text, links, note tags, strike-through, tables and images stay). Each section becomes a window-style ' +
              'table: the heading in a title bar, then one shaded row per refs item.',
          ),
        sections: z
          .array(
            z.object({
              heading: z.string().max(300).optional().describe('Heading added above these blocks.'),
              headingLevel: z.number().int().min(1).max(3).optional().describe('Heading level (default 2).'),
              refs: z
                .array(z.union([z.number().int().min(1), z.string()]))
                .optional()
                .describe(
                  'Block numbers or ranges like "3-7", in the order to copy them; "page:block" or "page:from-to" when ' +
                    'merging several sources. With theme "developer", each item is one row.',
                ),
              panel: z
                .enum(PANELS)
                .optional()
                .describe('Theme "developer" only: "dark" renders the section as a terminal (for commands); default "light".'),
            }),
          )
          .min(1)
          .max(300),
        omit: z
          .array(z.union([z.number().int().min(1), z.string()]))
          .optional()
          .describe('Blocks deliberately left out, written like refs; report them to the user.'),
      },
      annotations: { readOnlyHint: false, destructiveHint: false, idempotentHint: false, openWorldHint: true },
    },
    safe(async ({ sectionId, title, sourcePageId, sourceVersion, sources, theme = 'original', sections, omit = [] }) => {
      if (sources ? sourcePageId !== undefined || sourceVersion !== undefined : !sourcePageId || !sourceVersion) {
        throw new Error('Give either sourcePageId and sourceVersion, or sources.');
      }
      const wanted = sources ?? [{ pageId: sourcePageId, version: sourceVersion }];
      if (new Set(wanted.map((source) => source.pageId)).size !== wanted.length) {
        throw new Error('sources lists a page more than once.');
      }
      const pages = [];
      for (const [index, { pageId, version }] of wanted.entries()) {
        const id = encodeId(pageId, sources ? `sources[${index}].pageId` : 'sourcePageId');
        const [meta, html] = await Promise.all([
          reader.get(`/me/onenote/pages/${id}?$select=${PAGE_FIELDS}&$expand=${PARENTS}`),
          reader.getText(`/me/onenote/pages/${id}/content`),
        ]);
        const { blocks, version: current } = extractBlocks(html);
        if (current !== version) {
          const which = wanted.length > 1 ? `Source page ${index + 1} (${JSON.stringify(meta.title ?? '')})` : 'The source page';
          throw new Error(`${which} changed since it was read (blocksVersion differs). Call getPage with format "blocks" again.`);
        }
        pages.push({ meta, blocks });
      }
      const { bodyHtml, used, omitted } = composeBody({ sources: pages.map((page) => page.blocks), sections, omit, theme });
      const { html: body, parts } = await attachResources(bodyHtml, (url) => reader.getBinary(url));
      const sourceLines = pages.map(({ meta }, index) => {
        const source = [meta.parentNotebook?.displayName, meta.parentSection?.displayName, meta.title].join(' / ');
        const label = pages.length > 1 ? `Source ${index + 1}` : 'Source';
        return `${label}: ${source} (last modified ${meta.lastModifiedDateTime ?? 'unknown'})`;
      });
      const { page, section, titleWarning } = await guard.createPage({ title, sectionId, bodyXhtml: sourceLinesHtml(sourceLines, theme) + body, parts });
      return ok({
        created: true,
        id: page?.id,
        title,
        notebook: section.notebookName,
        section: section.name,
        webUrl: page?.links?.oneNoteWebUrl?.href,
        ...(titleWarning ? { titleWarning } : {}),
        blocksCopied: used.length,
        omitted,
        filesCopied: parts.length,
        verification: await verifyNewPage(page?.id, used, parts),
      });
    }),
  );

  server.registerTool(
    'appendToPage',
    {
      title: `Append to a page in ${writeScope}`,
      description: `Append content to the end of a page. Only pages in ${writeScope} can be changed.`,
      inputSchema: {
        pageId: z.string().describe('Page ID.'),
        content: z.string().min(1).max(1_000_000).describe('Content to append.'),
        contentFormat,
      },
      annotations: { readOnlyHint: false, destructiveHint: false, idempotentHint: false, openWorldHint: true },
    },
    safe(async ({ pageId, content, contentFormat: format = 'markdown' }) => {
      const { page } = await guard.patchPage(pageId, [
        { target: 'body', action: 'append', content: toXhtmlFragment(content, format) },
      ]);
      return ok({ updated: true, id: page.id, title: page.title });
    }),
  );

  server.registerTool(
    'updatePage',
    {
      title: `Update a page in ${writeScope}`,
      description:
        `Apply OneNote PATCH commands to a page. Only pages in ${writeScope} can be changed. ` +
        'target is "body", "title" (action must be "replace", content is plain text), "#<data-id>", or a generated ' +
        'element id from getPage with format "html" (for example "p:{...}{12}"). action is append, insert ' +
        '(with position before or after), prepend or replace.',
      inputSchema: {
        pageId: z.string().describe('Page ID.'),
        commands: z
          .array(
            z.object({
              target: z.string().regex(UPDATE_TARGET, 'Invalid target.'),
              action: z.enum(['append', 'insert', 'prepend', 'replace']),
              position: z.enum(['before', 'after']).optional(),
              content: z.string().max(1_000_000),
              contentFormat,
            }),
          )
          .min(1)
          .max(50),
      },
      annotations: { readOnlyHint: false, destructiveHint: true, idempotentHint: false, openWorldHint: true },
    },
    safe(async ({ pageId, commands }) => {
      const patch = commands.map((command) => {
        if (command.target === 'title') {
          if (command.action !== 'replace') throw new Error('The title target only supports action "replace".');
          return { target: 'title', action: 'replace', content: command.content };
        }
        const result = {
          target: command.target,
          action: command.action,
          content: toXhtmlFragment(command.content, command.contentFormat ?? 'markdown'),
        };
        if (command.position) result.position = command.position;
        return result;
      });
      const { page } = await guard.patchPage(pageId, patch);
      return ok({ updated: true, id: page.id, title: page.title, commands: patch.length });
    }),
  );

  if (writeAll) return server;

  server.registerTool(
    'deletePage',
    {
      title: `Delete a page in ${writeScope}`,
      description: `Delete a page. Only pages in ${writeScope} can be deleted. expectedTitle must match the page title.`,
      inputSchema: {
        pageId: z.string().describe('Page ID.'),
        expectedTitle: z.string().describe('Current title of the page, as a safety check.'),
      },
      annotations: { readOnlyHint: false, destructiveHint: true, idempotentHint: true, openWorldHint: true },
    },
    safe(async ({ pageId, expectedTitle }) => {
      const { page } = await guard.assertPageWritable(pageId);
      if ((page.title ?? '').trim() !== expectedTitle.trim()) {
        throw new WriteDeniedError(`Not deleted: the page title is "${page.title}", not "${expectedTitle}".`);
      }
      await guard.deletePage(pageId);
      return ok({ deleted: true, id: page.id, title: page.title });
    }),
  );

  return server;
}
