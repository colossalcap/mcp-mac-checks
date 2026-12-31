import assert from "node:assert/strict";
import { mkdtempSync, readdirSync, rmSync } from "node:fs";
import { createServer } from "node:http";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { after, before, describe, test } from "node:test";
import { setTimeout as wait } from "node:timers/promises";
import { ACADEMIC, cleanEnv, NODE_MAJOR, redirected, Server } from "../lib/server.mjs";

const tooOld = NODE_MAJOR < 24 && "needs Node 24 or later";
// The free services limit how often one address may ask, and GitHub's Macs share addresses.
const LIMITED = /limit|too many|429|busy/i;

describe("Academic research, with the real Crossref and OpenAlex", { skip: tooOld }, () => {
  const folder = mkdtempSync(join(tmpdir(), "started-from-"));
  let server;
  before(async () => (server = await Server.start(ACADEMIC, { cwd: folder })));
  after(() => rmSync(folder, { recursive: true, force: true }));

  /** A check that a service refused to answer proves nothing, so it is skipped, never passed. */
  const real = (name, tool, args, check) =>
    test(name, async (t) => {
      let answer;
      for (const seconds of [0, 20, 60]) {
        await wait(seconds * 1000);
        answer = await server.call(tool, args);
        if (!answer.failed || !LIMITED.test(answer.text)) break;
      }
      if (answer.failed && LIMITED.test(answer.text)) return t.skip(`not checked, the service limited us: ${answer.text.slice(0, 200)}`);
      check(answer);
    });
  const found = (...patterns) => (answer) => {
    assert.equal(answer.failed, false, answer.text.slice(0, 800));
    for (const pattern of patterns) assert.match(answer.text, pattern);
  };
  const refused = (...patterns) => (answer) => {
    assert.equal(answer.failed, true, `expected an error, got ${answer.text.slice(0, 300)}`);
    assert.doesNotMatch(answer.text, /NOT FOUND/);
    for (const pattern of patterns) assert.match(answer.text, pattern);
  };

  test("offers its seven tools", async (t) => {
    t.diagnostic(`NOTE Tested ${ACADEMIC.split("@")[0]} ${server.info.serverInfo.version}.`);
    const { tools } = await server.request("tools/list");
    assert.deepEqual(tools.map((tool) => tool.name).sort(), ["crossref_format_citations", "crossref_get_work", "crossref_search_works", "openalex_describe_fields", "openalex_get_citation_graph", "openalex_resolve_name", "openalex_search_entities"]);
  });

  real("gets a real paper by its DOI", "crossref_get_work", { doi: "10.1038/nature12373" }, found(/Nanometre-scale thermometry in a living cell/i, /Kucsko/));
  real("shows that a paper was retracted", "crossref_get_work", { doi: "10.1016/S0140-6736(97)11096-0" }, found(/retract/i));
  real("says NOT FOUND for an invented DOI", "crossref_get_work", { doi: "10.1038/this-does-not-exist-2026" }, found(/^NOT FOUND\./));
  real("says that an arXiv DOI is real but not in Crossref", "crossref_get_work", { doi: "10.48550/arXiv.1706.03762" }, found(/^NOT IN CROSSREF/));
  real("finds the DOI of a reference", "crossref_search_works", { queryBibliographic: "Kucsko Nanometre-scale thermometry in a living cell Nature 2013" }, found(/10\.1038\/nature12373/i));
  real("writes BibTeX", "crossref_format_citations", { dois: ["10.1038/nature12373"], format: "bibtex" }, found(/@article/i, /Kucsko/));
  real("writes an APA citation", "crossref_format_citations", { dois: ["10.1038/nature12373"], format: "text", style: "apa" }, found(/Kucsko/, /2013/));
  real("finds papers on a subject", "openalex_search_entities", { entity_type: "works", query: "retrieval augmented generation", per_page: 3 }, found(/authors/i, /retriev/i));
  real("searches with accents and Chinese", "openalex_search_entities", { entity_type: "works", query: "机器学习 éducation", per_page: 3 }, (answer) => assert.equal(answer.failed, false, answer.text.slice(0, 800)));
  real("gets a paper from OpenAlex by its DOI", "openalex_search_entities", { entity_type: "works", id: "10.1038/nature12373" }, found(/thermometry/i));
  real("turns a name into an ID", "openalex_resolve_name", { query: "Massachusetts Institute of Technology", entity_type: "institutions" }, found(/I\d{6,}/));
  real("lists what cites a paper", "openalex_get_citation_graph", { seed_id: "10.1038/nature12373", direction: "citations", per_page: 3 }, found(/doi/i));
  real("lists the search fields", "openalex_describe_fields", { entity_type: "works", context: "filter", query: "year" }, found(/publication_year/));

  real("refuses a title given as an ID", "openalex_search_entities", { entity_type: "works", id: "Attention is all you need" }, refused(/needs an ID/));
  real("refuses a search without words", "openalex_search_entities", { entity_type: "works" }, refused(/at least one of/));
  real("refuses an input it doesn't know", "crossref_search_works", { queryBibliographic: "x", colour: "red" }, refused());
  real("refuses something that isn't a DOI", "crossref_get_work", { doi: "hello" }, refused());

  test("wrote nothing to the folder it was started from, and no search words to its log", () => {
    assert.deepEqual(readdirSync(folder), []);
    assert.deepEqual(server.noise, []);
    assert.doesNotMatch(server.stderr, /nature12373|thermometry/i);
  });

  test("stops by itself when the app closes", async () => {
    await server.stop();
  });
});

describe("Academic research, when the services fail", { skip: tooOld }, () => {
  const lookups = [
    ["crossref_get_work", { doi: "10.1038/nature12373" }],
    ["crossref_search_works", { queryBibliographic: "thermometry in a living cell" }],
    ["openalex_search_entities", { entity_type: "works", query: "thermometry" }],
    ["openalex_search_entities", { entity_type: "works", id: "10.1038/nature12373" }],
  ];
  for (const [what, reply] of [
    ["the connection breaks", (request) => request.socket.destroy()],
    ["they answer with an error", (_, response) => response.writeHead(500).end("{}")],
    ["they limit requests", (_, response) => response.writeHead(429, { "retry-after": "1" }).end("{}")],
    ["a login page answers instead", (_, response) => response.writeHead(200, { "content-type": "text/html" }).end("<html>Sign in to the wifi</html>")],
  ]) {
    test(`never says that a paper doesn't exist when ${what}`, async () => {
      const standIn = createServer(reply);
      await new Promise((done) => standIn.listen(0, "127.0.0.1", done));
      const server = await Server.start(ACADEMIC, { env: cleanEnv(redirected(`http://127.0.0.1:${standIn.address().port}`)) });
      try {
        const answers = await Promise.all(lookups.map(([tool, args]) => server.call(tool, args)));
        answers.forEach((answer, n) => {
          assert.equal(answer.failed, true, `${lookups[n][0]} hid the failure: ${answer.text.slice(0, 300)}`);
          assert.doesNotMatch(answer.text, /NOT FOUND|does not exist/);
        });
      } finally {
        await server.stop();
        standIn.closeAllConnections();
        standIn.close();
      }
    });
  }
});
