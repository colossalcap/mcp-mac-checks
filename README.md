# MCP checks on a Mac

Checks that two small [MCP](https://modelcontextprotocol.io) servers on npm install, start and respond on a real Mac, using GitHub's own Macs:

- [`onedrive-app-folder-mcp`](https://www.npmjs.com/package/onedrive-app-folder-mcp)
- [`academic-research-mcp`](https://www.npmjs.com/package/academic-research-mcp)

Each check starts the published package with `npx`, as a desktop app would, and talks to it over stdio.

## What is checked

- Installing from npm into an empty cache, and starting with only the few settings that a desktop app passes on.
- Every tool, with normal, wrong and odd inputs.
- Mac file names and permissions: accents, screenshots, capitals, links, quarantined and locked files.
- OneDrive **against a simulated Microsoft** (`lib/fake-microsoft.mjs`). No account and no real sign-in is used.
- Real searches in Crossref and OpenAlex, and what the server says when they fail. If a service limits the shared address of GitHub's Macs, that check is shown as skipped, not as passed.

Not checked: a real Microsoft sign-in, a real OneDrive, the desktop app itself, and the permission questions a Mac asks when an app opens Documents, Desktop or Downloads.

## Running it

It runs after each change here, once a day if a new test version was published on npm, and by hand under **Actions → Mac checks → Run workflow**, where a version can be chosen.

On your own Mac, with Node 24 or later: `npm test`. Nothing needs to be installed. It makes a temporary folder in your home folder and removes it again.
