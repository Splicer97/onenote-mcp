# OneNote MCP Server (personal account, guarded fork)

A Model Context Protocol (MCP) server that lets AI assistants read Microsoft OneNote, and optionally edit pages in selected sections, for a **personal Microsoft account**.

> Fork of [danosb/onenote-mcp](https://github.com/danosb/onenote-mcp), which builds on [azure-onenote-mcp-server](https://github.com/ZubeidHendricks/azure-onenote-mcp-server) by Zubeid Hendricks. The server was rewritten; see [Changes from upstream](#changes-from-upstream).

## Access model

The server is **read-only by default**. Set `ONENOTE_ACCESS` to choose the write scope.

| Mode | Started with | Tools |
| --- | --- | --- |
| `read-only` (default) | no `ONENOTE_*` settings, or `ONENOTE_ACCESS=read-only` | read tools only; the Graph client has no write capability |
| `write-section` | `ONENOTE_ACCESS=write-section` and `ONENOTE_WRITE_SECTION=<section name>` | read tools plus `createPage`, `composePage`, `appendToPage`, `updatePage`, `deletePage` |
| `write-all` | `ONENOTE_ACCESS=write-all` | read tools plus `createPage`, `composePage`, `appendToPage`, and `updatePage` in all accessible sections |

In `write-section` mode, the guard (`lib/guard.mjs`) resolves the section by name, case-insensitive. Set `ONENOTE_WRITE_NOTEBOOK` to limit the match to one notebook. Writes are refused when no section matches or more than one does. The guard resolves the section again before every write, so renaming the section or adding a second section with the same name revokes write access immediately. Before each page write, the guard also reads the target page from Graph and checks its parent section, then writes to the page ID Graph returned. The Graph layer (`lib/graph.mjs`) sends only three write shapes: create a page in a section, PATCH a page's content, and delete a page. It refuses every other method, path and host.

Sign-in uses the `consumers` authority, so only personal Microsoft accounts (Outlook.com, Live, Hotmail) can sign in. Work or school accounts are rejected, and so is a cached account that isn't personal.

Password-protected sections can't be read through Microsoft Graph. `searchPages` skips them and lists them in `skippedSections`.

## Install

Requires Node.js 20 or later.

```
cd onenote-mcp
npm install
npm test
npm run auth
```

`npm run auth` prints a URL (`https://www.microsoft.com/link`) and a code. Sign in with your **personal** Microsoft account and accept the consent prompt for OneNote and basic profile. MSAL keeps the token cache, including the refresh token, in macOS Keychain on Mac, and in `msal-cache.json` under the cache directory on Windows and Linux. Sessions renew silently from that cache, so you don't sign in again every hour. Other commands:

```
npm run auth -- --status     # show the signed-in account
npm run auth -- --sign-out   # remove the cached account
```

To migrate an existing Mac installation, close sessions running the old server and run `npm run auth -- --migrate-keychain`. The command saves the cache to Keychain, verifies the session through MSAL, then removes the original JSON file. The Mac cache directory holds only the Keychain synchronization marker and lock.

For the Windows and Linux file cache, saves run one at a time and atomically replace the file. Processes don't lock the cache against each other, so close Copilot sessions that use the server before you sign out. A session that refreshes its token at that moment could save the account back.

An assistant can also sign in through the `authenticate` tool. It returns the URL and code, and the user finishes in a browser.

## Configuration

| Variable | Default | Meaning |
| --- | --- | --- |
| `ONENOTE_ACCESS` | `read-only` | `read-only`, `write-section`, or `write-all`. Any other value means read-only. |
| `ONENOTE_WRITE_SECTION` | (none) | Name of the only writable section (`write-section` mode). |
| `ONENOTE_WRITE_NOTEBOOK` | (none) | Notebook that must contain the writable section. |
| `ONENOTE_CACHE_DIR` | `%LOCALAPPDATA%\onenote-mcp` | Folder for the file cache or macOS Keychain synchronization marker. |
| `ONENOTE_CLIENT_ID` | `14d82eec-204b-4c2f-b7e8-296a70dab67e` | Public client ID ("Microsoft Graph Command Line Tools"). It must allow personal accounts and the device code flow. |

### Codex

After installing dependencies and signing in with `npm run auth`, add this entry to `~/.codex/config.toml` or replace your existing `[mcp_servers.onenote]` entry:

```toml
[mcp_servers.onenote]
command = "/absolute/path/to/node"
args = ["/absolute/path/to/onenote-mcp/onenote-mcp.mjs"]
env = { ONENOTE_ACCESS = "write-all" }
```

Run `command -v node` after selecting Node.js 20 or later to get the first path. Use the absolute path to the server script for the second. Restart Codex and ask it to list your OneNote notebooks to verify the connection. In `write-all` mode, pass a destination `sectionId` to `createPage` and `composePage`.

### GitHub Copilot CLI

Read-only for every session, in `~/.copilot/mcp-config.json`:

```json
{
  "mcpServers": {
    "onenote": {
      "type": "local",
      "command": "node",
      "args": ["C:\\path\\to\\onenote-mcp\\onenote-mcp.mjs"],
      "env": { "ONENOTE_ACCESS": "read-only" },
      "tools": ["authStatus", "authenticate", "listNotebooks", "listSections", "listPages", "getPage", "searchPages"]
    }
  }
}
```

Writable in one folder: put a `.mcp.json` with a server of the **same name** in that folder. Copilot CLI loads workspace servers from trusted folders, and they replace a user-level server of the same name:

```json
{
  "mcpServers": {
    "onenote": {
      "type": "local",
      "command": "node",
      "args": ["C:\\path\\to\\onenote-mcp\\onenote-mcp.mjs"],
      "env": {
        "ONENOTE_ACCESS": "write-section",
        "ONENOTE_WRITE_SECTION": "AI Manage",
        "ONENOTE_WRITE_NOTEBOOK": "My Notebook"
      }
    }
  }
}
```

Other MCP clients (Claude Desktop, Cursor, VS Code) use the same `command`, `args` and `env`.

## Tools

| Tool | Mode | Description |
| --- | --- | --- |
| `authStatus` | all | Signed-in account, access mode and the resolved writable section |
| `authenticate` | all | Start device code sign-in (personal accounts only) |
| `listNotebooks` | all | All notebooks |
| `listSections` | all | Sections, including ones in section groups; filter by `notebookId` or `notebookName` |
| `listPages` | all | Pages of a section (`sectionId`, or `sectionName` plus optional `notebookName`) |
| `getPage` | all | Page content as Markdown (default), raw HTML with element IDs (`format: "html"`), or numbered blocks plus a `blocksVersion` for `composePage` (`format: "blocks"`) |
| `searchPages` | all | Finds pages by title (default), body text (`matchIn: "content"`), or either (`matchIn: "both"`). Optionally filter by notebook or section. Content searches scan up to `scanLimit` candidates (default 100, max 500) and report whether that limit cut the search short. |
| `createPage` | write-section, write-all | New page in the writable section; `content` is Markdown, HTML or text, or `contentFile` names a local file to use as the body; `files` uploads local files with the page (see below) |
| `composePage` | write-section, write-all | New page in the writable section built from the blocks of one source page or several merged pages, copied verbatim under added headings, optionally restyled with `theme: "developer"` (see below) |
| `appendToPage` | write-section, write-all | Append content to a page in the writable section |
| `updatePage` | write-section, write-all | OneNote PATCH commands (`target`: `body`, `title`, `#data-id` or a generated element ID) |
| `deletePage` | write-section | Delete a page in the writable section; `expectedTitle` must match the page title |

Content conversion (`lib/convert.mjs`):

- Writes: Markdown becomes XHTML. `- [ ]` and `- [x]` items become OneNote to-do tags, and code blocks become one Consolas paragraph per line. Strikethrough becomes a styled span. Scripts, forms and event handlers are removed.
- Reads: OneNote HTML becomes Markdown. Styled spans become bold, italic, strikethrough or code. Runs of monospace paragraphs become fenced code blocks, except paragraphs with strike-through or with a link whose text isn't its URL. Note tags show as `[ ]`, `[x]` or `[tag]`, and tables, images and attachments become Markdown.

### Reformatting without retyping (`composePage`)

`getPage` with `format: "blocks"` splits a page into numbered top-level blocks (paragraphs, tables, lists, images) and returns a `blocksVersion`. `composePage` takes a layout of sections, each with an optional heading and a list of block numbers or ranges such as `"3-7"`. It copies the blocks' original HTML into a new page in the writable section, so text is never retyped (`lib/compose.mjs`). Specifically, it:

- Refuses if the source page changed since it was read, if a block is used twice, or if a block is neither used nor listed in `omit`.
- Downloads images and attachments from the source page and uploads them with the new page (multipart request). Each part gets the content type the source page declares, or else the one its magic bytes indicate. Graph serves every resource as `application/octet-stream`, and OneNote drops image parts sent with that type.
- Starts the page with a line naming the source page.
- Re-reads the new page and reports in `verification` whether every copied block's characters appear in order and every image and attachment is byte-identical to the source (SHA-256).

To merge pages, pass `sources`, a list of `{ pageId, version }` (up to 20 pages, each listed once), instead of `sourcePageId` and `sourceVersion`. With more than one source, `refs` and `omit` name each block as `page:block`, where `page` is the source's 1-based position in the list, for example `"2:5"` or the range `"2:3-7"`. A section can mix blocks from several pages. Every block of every source page must be used exactly once or omitted, each source page is checked for changes, and the new page starts with one `Source N:` line per source page.

With `theme: "developer"`, the page also gets one consistent look instead of the source's mixed formatting. Every block is set in Consolas 10.5pt with GitHub-style colours, and the source's fonts, sizes, colours, highlights, bold, italic and underline are dropped. Text, links, note tags, strike-through, tables and images stay, and tables keep their borders. Each section becomes a window-style table, with the heading in a title bar and one shaded row per `refs` item, so list related blocks as one range. A section with `panel: "dark"` is rendered as a terminal, for commands.

OneNote returns attachments as XHTML self-closing tags (`<object ... />`). HTML parsers ignore that slash, so the server expands such tags before parsing; otherwise an attachment would swallow the content after it.

### Uploading local files (`createPage`)

`files` uploads local files with a new page. Each entry has a `name` (letters and digits), an absolute `path` and, optionally, a `contentType`. The body refers to a file as `name:<name>`:

- `<img src="name:scan" />`, or `![scan](name:scan)` in Markdown, shows an image.
- `<object data-attachment="letter.pdf" data="name:letter" type="application/pdf"></object>` attaches a file.
- `<img data-render-src="name:letter" />` shows each page of a PDF as an image.

`contentFile` is the absolute path of a local UTF-8 file to use as the page body instead of `content`, so a prepared page isn't retyped.

The server sends nothing if a listed file isn't referenced in the body, a reference has no file, a path isn't absolute, a file is empty, or a file shown with `<img src>` isn't an image. It never uploads its own token cache: files in that folder are recognised by their identity on disk, so a UNC path, a mapped drive or a hard link to them is refused as well, and so is any file with the shape of an MSAL token cache. The name `Presentation` is reserved for the page itself. The server also keeps to Microsoft Graph's limits for a new page: five files, and 4 MB for the whole request. To upload more, spread the files over several pages; files can't be added to a page later.

After creating the page, the server reads it back and reports in `verification` whether each uploaded image and attachment is on the page byte for byte (SHA-256). A PDF used only with `data-render-src` isn't kept on the page, so its `onPage` is `null`.

## Development

`npm install` sets up the Husky pre-commit hook in a Git checkout. It runs `npm test` before each commit. Run `npm run prepare` to install the hook manually if dependencies were installed with scripts disabled.

`npm test` runs the unit tests against a fake Microsoft Graph, so they never contact OneNote. Put throwaway scripts in `.scratch/`, which git ignores. If you install packages through an npm registry mirror, run `npm run lockfile:public` before committing, so `package-lock.json` only references registry.npmjs.org. A test enforces this.

## Changes from upstream

- The tools take real arguments. Upstream tools ignored their input, apart from a Cursor-only `random_string`. `createPage` always wrote a fixed page into the first section, and `listPages` only listed the first section.
- MSAL with a persistent token cache replaces a raw one-hour access token in `.access-token.txt`. Sign-in is limited to personal accounts.
- The write guard is new: read-only by default, and writes are limited to one section.
- Content conversion between Markdown and OneNote HTML is new.
- Search handles password-protected sections, and Graph throttling (HTTP 429) is retried.
- The server uses the published `@modelcontextprotocol/sdk` package instead of a locally built SDK clone, and the standalone helper scripts were removed.
- Tests: `npm test` uses `node:test` with a fake Graph.

## License

MIT
