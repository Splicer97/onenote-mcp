import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import fs from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import { test } from 'node:test';
import { Client } from '@modelcontextprotocol/sdk/client/index.js';
import { InMemoryTransport } from '@modelcontextprotocol/sdk/inMemory.js';
import { loadConfig } from '../lib/config.mjs';
import { createOneNoteServer, READ_TOOLS, WRITE_TOOLS } from '../lib/server.mjs';
import { createFakeGraph, fakeAuth, SOURCE_HTML } from './fake-graph.mjs';

async function connect(env, fakeOptions) {
  const fake = createFakeGraph(fakeOptions);
  const server = createOneNoteServer({ config: loadConfig(env), auth: fakeAuth, fetchImpl: fake.fetchImpl });
  const [clientTransport, serverTransport] = InMemoryTransport.createLinkedPair();
  const client = new Client({ name: 'test', version: '1.0.0' });
  await Promise.all([server.connect(serverTransport), client.connect(clientTransport)]);
  const call = async (name, args = {}) => {
    try {
      const result = await client.callTool({ name, arguments: args });
      return { error: Boolean(result.isError), text: result.content.map((c) => c.text).join('\n') };
    } catch (error) {
      return { error: true, text: error.message };
    }
  };
  return { client, call, fake };
}

const WRITE_ENV = { ONENOTE_ACCESS: 'write-section', ONENOTE_WRITE_SECTION: 'AI Manage' };

test('read-only server exposes no write tools and sends no writes', async () => {
  const { client, call, fake } = await connect({});
  const names = (await client.listTools()).tools.map((t) => t.name).sort();
  assert.deepEqual(names, [...READ_TOOLS].sort());

  const page = await call('getPage', { pageId: 'page-journal' });
  assert.equal(page.error, false);
  assert.match(page.text, /body of page-journal/);
  assert.equal((await call('createPage', { title: 't', content: 'c' })).error, true);
  assert.equal(fake.writes().length, 0);
});

test('write-section server writes only inside the configured section', async () => {
  const { client, call, fake } = await connect(WRITE_ENV);
  const names = (await client.listTools()).tools.map((t) => t.name).sort();
  assert.deepEqual(names, [...READ_TOOLS, ...WRITE_TOOLS].sort());

  assert.equal((await call('createPage', { title: 'Plan', content: '- [ ] task' })).error, false);
  const outside = await call('createPage', { title: 'x', content: 'y', sectionId: 'sec-journal' });
  assert.equal(outside.error, true);
  assert.match(outside.text, /Write denied/);
  assert.equal((await call('appendToPage', { pageId: 'page-journal', content: 'x' })).error, true);
  assert.equal((await call('updatePage', { pageId: 'page-journal', commands: [{ target: 'title', action: 'replace', content: 'x' }] })).error, true);
  assert.equal((await call('deletePage', { pageId: 'page-journal', expectedTitle: 'Diary' })).error, true);
  assert.equal((await call('deletePage', { pageId: 'page-ai', expectedTitle: 'wrong title' })).error, true);
  assert.equal((await call('appendToPage', { pageId: 'page-ai', content: 'more' })).error, false);
  assert.equal((await call('deletePage', { pageId: 'page-ai', expectedTitle: 'AI notes' })).error, false);

  const writes = fake.writes();
  assert.deepEqual(
    writes.map((r) => `${r.method} ${r.path}`),
    [
      'POST /v1.0/me/onenote/sections/sec-ai/pages',
      'PATCH /v1.0/me/onenote/pages/page-ai/content',
      'DELETE /v1.0/me/onenote/pages/page-ai',
    ],
  );
  assert.match(writes[0].body, /<p data-tag="to-do">task<\/p>/);
});

test('write-all edits both sections and requires an explicit creation target', async () => {
  const { client, call, fake } = await connect({ ONENOTE_ACCESS: 'write-all' });
  assert.equal((await client.listTools()).tools.some(({ name }) => name === 'deletePage'), false);
  assert.equal((await call('createPage', { title: 'Untargeted', content: 'Body' })).error, true);
  assert.equal((await call('createPage', { title: 'Journal', content: 'Body', sectionId: 'sec-journal' })).error, false);
  assert.equal((await call('appendToPage', { pageId: 'page-journal', content: 'More' })).error, false);
  assert.equal((await call('appendToPage', { pageId: 'page-ai', content: 'More' })).error, false);
  assert.equal(JSON.parse((await call('listSections')).text).every(({ writable }) => writable), true);
  assert.equal(fake.writes().length, 3);
});

test('creation restores an empty Graph title before body edits', async () => {
  const { call, fake } = await connect(WRITE_ENV, { missingNewPageTitle: true });
  const result = await call('createPage', { title: 'Saved title', content: 'First line' });
  assert.equal(result.error, false, result.text);
  const { id, titleWarning } = JSON.parse(result.text);
  assert.equal(titleWarning, undefined);
  assert.deepEqual(JSON.parse(fake.writes()[1].body), [
    { target: 'title', action: 'replace', content: 'Saved title' },
  ]);
  assert.equal((await call('appendToPage', { pageId: id, content: 'Second line' })).error, false);
  const page = await call('getPage', { pageId: id });
  assert.match(page.text, /"title": "Saved title"/);
  assert.match(page.text, /First line\s+Second line/);
});

test('searchPages searches visible body text and reports when the scan limit cuts off results', async () => {
  const { call } = await connect({}, { pages: {
    'page-journal': { id: 'page-journal', title: 'Diary', parentSection: { id: 'sec-journal', displayName: 'Journal' },
      html: '<title>Head only</title><p>План <strong>на лето</strong></p><p>2027</p><script>hidden phrase</script>' },
    'page-ai': { id: 'page-ai', title: 'AI notes', parentSection: { id: 'sec-ai', displayName: 'AI Manage' } },
  } });
  const search = async (args) => {
    const result = await call('searchPages', args);
    assert.equal(result.error, false, result.text);
    return JSON.parse(result.text);
  };
  const body = await search({ query: 'план на ЛЕТО 2027', matchIn: 'content', sectionName: 'Journal' });
  assert.deepEqual(body.results.map(({ id }) => id), ['page-journal']);
  assert.equal(body.scanLimitReached, false);
  for (const query of ['Head only', 'hidden phrase']) {
    assert.deepEqual((await search({ query, matchIn: 'content' })).results, []);
  }
  assert.deepEqual((await search({ query: 'Diary', matchIn: 'both' })).results.map(({ id }) => id), ['page-journal']);
  const limited = await search({ query: 'missing text', matchIn: 'content', scanLimit: 1 });
  assert.equal(limited.scannedPages, 1);
  assert.equal(limited.scanLimitReached, true);
});

test('searchPages skips password-protected sections', async () => {
  const { call } = await connect({}, { encrypted: ['sec-journal'] });
  const result = await call('searchPages', { query: 'notes' });
  assert.equal(result.error, false);
  const body = JSON.parse(result.text);
  assert.deepEqual(body.results.map((p) => p.id), ['page-ai']);
  assert.match(body.skippedSections[0], /Journal \(password protected\)/);
});

test('composePage copies blocks and images verbatim into the writable section only', async () => {
  const imageBytes = Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x00, 0xff, 0x0d, 0x0a]);
  const fileBytes = Buffer.from('%PDF-1.7 \x00\xff binary');
  const pages = {
    'page-src': {
      id: 'page-src',
      title: 'Notes',
      lastModifiedDateTime: '2020-01-01T00:00:00Z',
      parentSection: { id: 'sec-journal', displayName: 'Journal' },
      parentNotebook: { id: 'nb-1', displayName: 'Personal' },
      html: SOURCE_HTML,
    },
  };
  const resources = {
    'res-1': { bytes: imageBytes, contentType: 'image/png' },
    'res-2': { bytes: fileBytes, contentType: 'application/pdf' },
  };
  const { call, fake } = await connect(WRITE_ENV, { pages, resources });

  const listing = await call('getPage', { pageId: 'page-src', format: 'blocks' });
  const header = JSON.parse(listing.text.split('\n\n---\n\n')[0]);
  assert.equal(header.blockCount, 7);
  assert.match(listing.text, /^\[4\] object: \[attachment: doc\.pdf\]/m);
  assert.match(listing.text, /^\[5\] p: after attachment$/m);
  assert.match(listing.text, /^\[6\] img: \(image\) screenshot text$/m);

  const base = { title: 'Notes (reformatted)', sourcePageId: 'page-src', sourceVersion: header.blocksVersion };
  const sections = [{ heading: 'Keys', refs: [1, 6] }, { heading: 'Rest', refs: ['2-5'] }];
  assert.match((await call('composePage', { ...base, sections })).text, /Not placed: 7/);
  assert.match((await call('composePage', { ...base, sourceVersion: 'stale', sections, omit: [7] })).text, /source page changed/);
  assert.equal(fake.writes().length, 0);

  const result = await call('composePage', { ...base, sections, omit: [7] });
  assert.equal(result.error, false, result.text);
  const body = JSON.parse(result.text);
  assert.deepEqual([body.blocksCopied, body.omitted, body.filesCopied], [6, [7], 2]);
  assert.deepEqual(body.verification, {
    ok: true,
    mismatchedBlocks: [],
    images: { expected: 1, found: 1, identical: 1 },
    attachments: { expected: 1, found: 1, identical: 1 },
  });

  assert.deepEqual(fake.writes().map((r) => `${r.method} ${r.path}`), ['POST /v1.0/me/onenote/sections/sec-ai/pages']);
  const [created] = fake.state.created;
  assert.match(created.posted, /<p style="color:#7f7f7f">Source: Personal \/ Journal \/ Notes \(last modified 2020-01-01T00:00:00Z\)<\/p><h2>Keys<\/h2>/);
  assert.match(created.posted, /beta p\*\*\*w0rd &lt;host IP&gt;/);
  assert.match(created.posted, /<img [^>]*src="name:part1"/);
  assert.match(created.posted, /<object data-attachment="doc\.pdf" type="application\/pdf" data="name:part2"><\/object><p>after attachment<\/p>/);
  assert.doesNotMatch(created.posted, /position:absolute|gamma/);
  assert.deepEqual(created.parts.find((p) => p.name === 'part1').bytes, imageBytes);
  assert.deepEqual(created.parts.find((p) => p.name === 'part2').bytes, fileBytes);

  const themed = await call('composePage', { ...base, theme: 'developer', sections: [{ ...sections[0], panel: 'dark' }, sections[1]], omit: [7] });
  assert.equal(themed.error, false, themed.text);
  assert.equal(JSON.parse(themed.text).verification.ok, true);
  const { posted } = fake.state.created[1];
  assert.match(posted, /<body><p style="font-family:Consolas;font-size:9pt;color:#59636e;[^"]*">Source: Personal \/ Journal \/ Notes \(last modified 2020-01-01T00:00:00Z\)<\/p>/);
  assert.match(posted, /<td style="background-color:#161b22;[^"]*"><img [^>]*src="name:part1"/);
});

test('composePage merges several source pages into one page', async () => {
  const page = (id, title, lastModifiedDateTime, body) => ({
    id,
    title,
    lastModifiedDateTime,
    parentSection: { id: 'sec-journal', displayName: 'Journal' },
    parentNotebook: { id: 'nb-1', displayName: 'Personal' },
    html: `<html><head><title>${title}</title></head><body>${body}</body></html>`,
  });
  const pages = {
    'page-a': page('page-a', 'Part one', '2020-01-01T00:00:00Z', '<p>one-a</p><p>one-b</p>'),
    'page-b': page('page-b', 'Part two', '2020-02-02T00:00:00Z', '<p>two-a</p>'),
  };
  const { call, fake } = await connect(WRITE_ENV, { pages });
  const version = async (pageId) => JSON.parse((await call('getPage', { pageId, format: 'blocks' })).text.split('\n\n---\n\n')[0]).blocksVersion;
  const sources = [
    { pageId: 'page-a', version: await version('page-a') },
    { pageId: 'page-b', version: await version('page-b') },
  ];
  const base = { title: 'Parts (merged)', sources, theme: 'developer', sections: [{ heading: 'All', refs: ['2:1', '1:1-2'] }] };

  const { sources: _sources, ...noSource } = base;
  assert.match((await call('composePage', noSource)).text, /Give either sourcePageId and sourceVersion, or sources/);
  assert.match((await call('composePage', { ...base, sourcePageId: 'page-a', sourceVersion: sources[0].version })).text, /Give either/);
  assert.match((await call('composePage', { ...base, sources: [sources[0], sources[0]] })).text, /lists a page more than once/);
  assert.match((await call('composePage', { ...base, sources: [sources[0], { ...sources[1], version: 'stale' }] })).text, /Source page 2 \("Part two"\) changed/);
  assert.equal(fake.writes().length, 0);

  const result = await call('composePage', base);
  assert.equal(result.error, false, result.text);
  const body = JSON.parse(result.text);
  assert.deepEqual([body.blocksCopied, body.omitted, body.verification.ok], [3, [], true]);
  const { posted } = fake.state.created[0];
  assert.match(posted, /<body><p [^>]*>Source 1: Personal \/ Journal \/ Part one \(last modified 2020-01-01T00:00:00Z\)<\/p><p [^>]*>Source 2: Personal \/ Journal \/ Part two \(last modified 2020-02-02T00:00:00Z\)<\/p>/);
  assert.match(posted, /<td [^>]*><p [^>]*>two-a<\/p><\/td><\/tr><tr><td [^>]*><p [^>]*>one-a<\/p><p [^>]*>one-b<\/p><\/td>/);
});

test('createPage uploads local files and takes its body from a file', async (t) => {
  const folder = await fs.mkdtemp(path.join(os.tmpdir(), 'onenote-mcp-test-'));
  t.after(() => fs.rm(folder, { recursive: true, force: true }));
  const save = async (name, data) => {
    const file = path.join(folder, name);
    await fs.mkdir(path.dirname(file), { recursive: true });
    await fs.writeFile(file, data);
    return file;
  };
  const scanBytes = Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a, 0x00, 0xff]);
  const letterBytes = Buffer.from('%PDF-1.7 \x00\xff binary', 'latin1');
  const scan = { name: 'scan', path: await save('scan.png', scanBytes) };
  const letter = { name: 'letter', path: await save('letter.pdf', letterBytes) };
  const contentFile = await save(
    'body.html',
    '\uFEFF<p>Nummer 12345 für Zoë</p><img src="name:scan" alt="scan" />' +
      '<object data-attachment="letter.pdf" data="name:letter" type="application/pdf" /><p>after</p>',
  );
  const { call, fake } = await connect({ ...WRITE_ENV, ONENOTE_CACHE_DIR: path.join(folder, 'cache') });
  const base = { title: 'Record', contentFile, contentFormat: 'html' };
  const refused = async (args) => {
    const result = await call('createPage', { ...base, ...args });
    assert.equal(result.error, true, result.text);
    return result.text;
  };
  const padded = async (name, bytes) => save(name, Buffer.concat([bytes, Buffer.alloc(2_200_000)]));

  assert.match(await refused({ content: 'x', files: [scan, letter] }), /Give either content or contentFile/);
  assert.match(await refused({ files: [scan] }), /refers to name:letter, but files has no such entry/);
  assert.match(await refused({ files: [scan, letter, { name: 'spare', path: scan.path }] }), /Not referenced in the body: spare/);
  assert.match(await refused({ files: [scan, { name: 'letter', path: 'letter.pdf' }] }), /absolute path/);
  assert.match(await refused({ files: [scan, { name: 'letter', path: path.join(folder, 'none.pdf') }] }), /no such file/);
  assert.match(await refused({ files: [scan, { name: 'letter', path: await save('cache/msal-cache.json', '{}') }] }), /token-cache folder/);
  // Another path to the same file is refused as well (where the file system has hard links).
  const link = path.join(folder, 'linked.json');
  if (await fs.link(path.join(folder, 'cache', 'msal-cache.json'), link).then(() => true, () => false)) {
    assert.match(await refused({ files: [scan, { name: 'letter', path: link }] }), /token-cache folder/);
  }
  // So is a copy of a token cache anywhere else, which is known by its shape.
  const copy = await save('copy.json', '{"Account":{},"AccessToken":{},"RefreshToken":{}}');
  assert.match(await refused({ files: [scan, { name: 'letter', path: copy }] }), /looks like a sign-in token cache/);
  assert.match(await refused({ files: [{ name: 'scan', path: letter.path }, letter] }), /is application\/pdf, not an image/);
  const tooBig = [{ name: 'scan', path: await padded('big.png', scanBytes) }, { name: 'letter', path: await padded('big.pdf', letterBytes) }];
  assert.match(await refused({ files: tooBig }), /come to 4\.\d MB; Microsoft Graph accepts at most 4 MB/);
  const reserved = await call('createPage', {
    title: 'Deck',
    content: '<object data-attachment="deck.pdf" data="name:Presentation" type="application/pdf"></object>',
    files: [{ name: 'Presentation', path: letter.path }],
  });
  assert.match(reserved.text, /reserved for the page itself/);
  assert.equal(fake.writes().length, 0);

  const result = await call('createPage', { ...base, files: [scan, letter] });
  assert.equal(result.error, false, result.text);
  const digest = (bytes) => createHash('sha256').update(bytes).digest('hex');
  const body = JSON.parse(result.text);
  assert.equal(body.filesUploaded, 2);
  assert.deepEqual(body.verification, {
    ok: true,
    files: [
      { name: 'scan', bytes: scanBytes.length, sha256: digest(scanBytes), onPage: true },
      { name: 'letter', bytes: letterBytes.length, sha256: digest(letterBytes), onPage: true },
    ],
  });
  const [created] = fake.state.created;
  assert.match(
    created.posted,
    /<body><p>Nummer 12345 für Zoë<\/p><img src="name:scan" alt="scan" \/><object data-attachment="letter\.pdf" data="name:letter" type="application\/pdf"><\/object><p>after<\/p><\/body>/,
  );
  assert.deepEqual(
    created.parts.map((part) => [part.name, part.contentType]),
    [['Presentation', 'application/xhtml+xml'], ['scan', 'image/png'], ['letter', 'application/pdf']],
  );
  assert.deepEqual(created.parts[1].bytes, scanBytes);
  assert.deepEqual(created.parts[2].bytes, letterBytes);

  // Markdown: an image, and an attachment written the self-closing way, which must not swallow what follows.
  const markdown = await call('createPage', {
    title: 'Scan',
    content: '![scan](name:scan)\n\n<object data-attachment="letter.pdf" data="name:letter" type="application/pdf" />\n\nafter',
    files: [scan, letter],
  });
  assert.equal(markdown.error, false, markdown.text);
  assert.equal(JSON.parse(markdown.text).verification.ok, true);
  assert.match(
    fake.state.created[1].posted,
    /<p><img src="name:scan" alt="scan" \/><\/p>\s*<object data-attachment="letter\.pdf" data="name:letter" type="application\/pdf"><\/object>\s*<p>after<\/p>/,
  );
});
