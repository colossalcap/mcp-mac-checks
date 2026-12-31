import assert from "node:assert/strict";
import { execFileSync } from "node:child_process";
import { chmodSync, mkdirSync, mkdtempSync, readdirSync, rmSync, symlinkSync, writeFileSync } from "node:fs";
import { homedir, tmpdir } from "node:os";
import { join } from "node:path";
import { after, afterEach, before, describe, test } from "node:test";
import { fakeMicrosoft, TOKEN } from "../lib/fake-microsoft.mjs";
import { cleanEnv, ON_MAC, ONEDRIVE, redirected, Server } from "../lib/server.mjs";

const macOnly = { skip: !ON_MAC && "only on a Mac" };
const PDF = Buffer.from("%PDF-1.7\nsmall test file\n%%EOF\n");
const ZIP = Buffer.concat([Buffer.from("504b0304", "hex"), Buffer.alloc(3000, 7)]);
const PNG = Buffer.concat([Buffer.from("89504e470d0a1a0a", "hex"), Buffer.alloc(500, 3)]);

describe("OneDrive, against a simulated Microsoft", () => {
  const home = mkdtempSync(join(homedir(), "mac-checks-"));
  // The folder name has a space and an accent, as folders on a Mac often do.
  const hermes = join(home, "Application Support", "Hermès");
  const settings = join(hermes, ".env");
  const outside = mkdtempSync(join(tmpdir(), "outside-home-"));
  let microsoft;
  let server;
  const signIn = (token) => writeFileSync(settings, `OTHER=1\nSAGE_GRAPH_TOKEN=${token}\nLAST=2\n`);
  const file = (name, bytes, folder = home) => (writeFileSync(join(folder, name), bytes), join(folder, name));
  const good = async (name, args) => {
    const answer = await server.call(name, args);
    assert.equal(answer.failed, false, answer.text);
    return answer.data;
  };
  const refused = async (name, args, expected) => {
    const answer = await server.call(name, args);
    assert.equal(answer.failed, true, `expected a refusal, got ${answer.text}`);
    assert.match(answer.text, expected);
  };

  before(async () => {
    mkdirSync(hermes, { recursive: true });
    signIn(TOKEN);
    microsoft = await fakeMicrosoft();
    server = await Server.start(ONEDRIVE, { env: cleanEnv({ HERMES_HOME: hermes, ...redirected(microsoft.address) }) });
  });
  afterEach(() => {
    microsoft.next = [];
    microsoft.token = TOKEN;
    signIn(TOKEN);
  });
  after(() => {
    microsoft?.close();
    for (const folder of [home, outside]) rmSync(folder, { recursive: true, force: true });
  });

  test("offers its eight tools", async (t) => {
    t.diagnostic(`NOTE Tested ${ONEDRIVE.split("@")[0]} ${server.info.serverInfo.version}.`);
    const { tools } = await server.request("tools/list");
    assert.deepEqual(tools.map((tool) => tool.name.replace("onedrive_", "")).sort(), ["list_artifacts", "list_versions", "read_artifact", "restore_version", "save_artifact", "share_link", "update_artifact", "upload_file"]);
  });

  test("saves, lists and reads text, also with accents, Chinese and emoji", async () => {
    const text = "# Plan\nCafé, 中文, 🙂\r\nlast line without an end";
    const saved = await good("onedrive_save_artifact", { name: "Café plan 中文.md", content_text: text });
    assert.equal(saved.name, "Café plan 中文.md");
    assert.equal((await good("onedrive_read_artifact", { item_id: saved.item_id })).content, text);
    const listed = await good("onedrive_list_artifacts", { name_contains: "café" });
    assert.deepEqual(listed.artifacts.map((item) => item.item_id), [saved.item_id]);
  });

  test("adds the mark that Excel needs to a CSV with Chinese text", async () => {
    const saved = await good("onedrive_save_artifact", { name: "marks.csv", content_text: "name,mark\n陈,1\n" });
    assert.equal(microsoft.bytes(saved.item_id).subarray(0, 3).toString("hex"), "efbbbf");
  });

  test("updates a file, and refuses an update based on an old copy", async () => {
    const saved = await good("onedrive_save_artifact", { name: "notes.txt", content_text: "one" });
    const { item_id } = saved;
    const updated = await good("onedrive_update_artifact", { item_id, revision: saved.revision, content_text: "two" });
    assert.equal(String(microsoft.bytes(item_id)), "two");
    await refused("onedrive_update_artifact", { item_id, revision: saved.revision, content_text: "three" }, /changed since it was last read/);
    microsoft.edit(item_id, "typed by the user");
    await refused("onedrive_update_artifact", { item_id, revision: updated.revision, content_text: "three" }, /changed since it was last read/);
    assert.equal(String(microsoft.bytes(item_id)), "typed by the user");
  });

  test("lists versions and brings one back", async () => {
    const saved = await good("onedrive_save_artifact", { name: "history.txt", content_text: "first" });
    const { item_id } = saved;
    await good("onedrive_update_artifact", { item_id, revision: saved.revision, content_text: "second" });
    const { versions } = await good("onedrive_list_versions", { item_id });
    assert.equal(versions.length, 2);
    await good("onedrive_restore_version", { item_id, version_id: versions[1].version_id });
    assert.equal((await good("onedrive_read_artifact", { item_id })).content, "first");
    await refused("onedrive_restore_version", { item_id, version_id: "../x" }, /not a valid version/);
    await refused("onedrive_restore_version", { item_id, version_id: "99.0" }, /could not find/);
  });

  test("makes a view link inside the organization, with an end date", async () => {
    const { item_id } = await good("onedrive_save_artifact", { name: "shared.md", content_text: "hello" });
    const link = await good("onedrive_share_link", { item_id, expires_in_days: 7 });
    assert.deepEqual([link.type, link.scope, link.note], ["view", "organization", null]);
    await refused("onedrive_share_link", { item_id, expires_in_days: 0 }, /between 1 and 365/);
    await refused("onedrive_share_link", { item_id, link_type: "anyone" }, /./);
  });

  test("uploads Word, Excel, PowerPoint, PDF and image files unchanged", async () => {
    for (const [name, bytes] of [["Report.docx", ZIP], ["Marks.xlsx", ZIP], ["Talk.pptx", ZIP], ["Paper.pdf", PDF], ["Photo.PNG", PNG]]) {
      const saved = await good("onedrive_upload_file", { path: file(name, bytes) });
      assert.equal(saved.name, name);
      assert.ok(microsoft.bytes(saved.item_id).equals(bytes), `${name} arrived changed`);
    }
  });

  test("uploads a 25 MB file in pieces, unchanged", async () => {
    const big = Buffer.concat([PDF, Buffer.alloc(25 * 1024 * 1024, "0123456789abcdef!")]);
    const saved = await good("onedrive_upload_file", { path: file("Big.pdf", big) });
    assert.ok(microsoft.bytes(saved.item_id).equals(big));
  });

  test("replaces an uploaded file only when told which one", async () => {
    const path = file("Budget.xlsx", ZIP);
    const saved = await good("onedrive_upload_file", { path });
    await refused("onedrive_upload_file", { path }, /already exists/);
    writeFileSync(path, Buffer.concat([ZIP, ZIP]));
    await good("onedrive_upload_file", { path, item_id: saved.item_id, revision: saved.revision });
    assert.equal(microsoft.bytes(saved.item_id).length, ZIP.length * 2);
  });

  test("uploads a file whose folder and name have spaces, quotes and brackets", async () => {
    const folder = join(home, "My Work (2026) & more");
    mkdirSync(folder);
    const saved = await good("onedrive_upload_file", { path: file("Student's report [final] 100%.pdf", PDF, folder) });
    assert.equal(saved.name, "Student's report [final] 100%.pdf");
  });

  test("uploads a Mac screenshot, which has a special space before AM", async () => {
    const name = "Screenshot 2026-12-31 at 9.41.00\u202fAM.png";
    const saved = await good("onedrive_upload_file", { path: file(name, PNG) });
    assert.ok(microsoft.bytes(saved.item_id).equals(PNG));
  });

  test("finds a Mac screenshot whose name was typed with a normal space", async () => {
    const path = file("Screenshot 2026-12-31 at 10.15.00\u202fPM.png", PNG);
    const saved = await good("onedrive_upload_file", { path: path.replace("\u202f", " ") });
    assert.ok(microsoft.bytes(saved.item_id).equals(PNG));
  });

  test("replaces a file when only the way its accents are stored differs", async () => {
    const usual = "Café budget.pdf".normalize("NFC");
    const item = microsoft.add(usual, "old");
    const { artifacts } = await good("onedrive_list_artifacts", { name_contains: usual });
    const { item_id, revision } = artifacts[0];
    assert.equal(item_id, item.id);
    await good("onedrive_upload_file", { path: file(usual.normalize("NFD"), PDF), item_id, revision });
    assert.ok(microsoft.bytes(item_id).equals(PDF));
  });

  test("finds a file whose accents the Mac stores in two parts, when asked for the usual way", macOnly, async () => {
    const onDisk = "Résumé.pdf".normalize("NFD");
    file(onDisk, PDF);
    assert.ok(readdirSync(home).includes(onDisk), "this Mac changed the name on disk");
    const saved = await good("onedrive_upload_file", { path: join(home, "Résumé.pdf".normalize("NFC")) });
    const { artifacts } = await good("onedrive_list_artifacts", { name_contains: "Résumé".normalize("NFC") });
    assert.deepEqual(artifacts.map((item) => item.item_id), [saved.item_id], `the file was saved as ${JSON.stringify(saved.name)} with ${saved.name.length} characters, and a search for the usual spelling doesn't find it`);
  });

  test("accepts a path typed with other capitals, as Macs do", macOnly, async () => {
    file("Mixed Case.pdf", PDF);
    assert.equal((await good("onedrive_upload_file", { path: join(home, "mixed case.PDF") })).name, "Mixed Case.pdf");
  });

  test("uploads a downloaded file that the Mac has marked as quarantined", macOnly, async () => {
    const path = file("Downloaded.pdf", PDF);
    execFileSync("/usr/bin/xattr", ["-w", "com.apple.quarantine", "0081;00000000;Safari;", path]);
    await good("onedrive_upload_file", { path });
  });

  test("refuses a file name with a slash in Finder, which OneDrive can't hold", macOnly, async () => {
    await refused("onedrive_upload_file", { path: file("Marks 1:2.pdf", PDF) }, /name is not valid in OneDrive/);
  });

  test("refuses files outside the home folder, also through a link inside it", async () => {
    const path = file("Secret.pdf", PDF, outside);
    await refused("onedrive_upload_file", { path }, /only upload files from the user's own folder/);
    symlinkSync(path, join(home, "Link.pdf"));
    await refused("onedrive_upload_file", { path: join(home, "Link.pdf") }, /only upload files from the user's own folder/);
    symlinkSync(outside, join(home, "Linked folder"));
    await refused("onedrive_upload_file", { path: join(home, "Linked folder", "Secret.pdf") }, /only upload files from the user's own folder/);
  });

  test("works when the upload folder is itself behind a link, as /tmp is on a Mac", async () => {
    const folder = mkdtempSync("/tmp/mac-checks-");
    const own = await Server.start(ONEDRIVE, { env: cleanEnv({ HERMES_HOME: hermes, SIT_ONEDRIVE_UPLOAD_ROOT: folder, ...redirected(microsoft.address) }) });
    try {
      const answer = await own.call("onedrive_upload_file", { path: file("Through a link.pdf", PDF, folder) });
      assert.equal(answer.failed, false, answer.text);
      const other = await own.call("onedrive_upload_file", { path: file("In home.pdf", PDF) });
      assert.match(other.text, /only upload files from the user's own folder/);
    } finally {
      await own.stop();
      rmSync(folder, { recursive: true });
    }
  });

  test("says what is wrong with a bad path or file", async () => {
    await refused("onedrive_upload_file", { path: "Report.docx" }, /full path/);
    await refused("onedrive_upload_file", { path: "~/Report.docx" }, /full path/);
    await refused("onedrive_upload_file", { path: "" }, /full path/);
    await refused("onedrive_upload_file", { path: join(home, "missing.docx") }, /could not open that file/);
    await refused("onedrive_upload_file", { path: file("fake.docx", "only text") }, /not a real \.docx/);
    await refused("onedrive_upload_file", { path: file("empty.pdf", "") }, /empty/);
    await refused("onedrive_upload_file", { path: file("list.numbers", ZIP) }, /Only these file types/);
    mkdirSync(join(home, "folder.docx"));
    await refused("onedrive_upload_file", { path: join(home, "folder.docx") }, /could not open that file/);
    const locked = file("locked.pdf", PDF);
    chmodSync(locked, 0o000);
    if (process.getuid() !== 0) await refused("onedrive_upload_file", { path: locked }, /could not open that file/);
  });

  test("refuses text in an Office file, wrong names and wrong inputs", async () => {
    await refused("onedrive_save_artifact", { name: "essay.docx", content_text: "hello" }, /Text can only be saved/);
    await refused("onedrive_save_artifact", { name: "a/b.md", content_text: "x" }, /name is not valid/);
    await refused("onedrive_save_artifact", { name: "run.sh", content_text: "x" }, /Only these file types/);
    await refused("onedrive_save_artifact", { name: "empty.md", content_text: "" }, /empty/);
    await refused("onedrive_save_artifact", { name: "none.md" }, /content_text or content_base64/);
    await refused("onedrive_save_artifact", { name: "large.txt", content_text: "x".repeat(4 * 1024 * 1024 + 1) }, /too large/);
    await refused("onedrive_read_artifact", { item_id: "../../me" }, /not a valid item ID/);
    await refused("onedrive_read_artifact", {}, /./);
    await refused("onedrive_list_artifacts", { limit: 0 }, /./);
    await refused("onedrive_delete_everything", {}, /./);
  });

  test("can't open a file in another OneDrive folder", async () => {
    const other = microsoft.add("private.md", "private", "OTHER");
    await refused("onedrive_read_artifact", { item_id: other.id }, /only work with files in its own OneDrive folder/);
    const { artifacts } = await good("onedrive_list_artifacts", { limit: 100 });
    assert.ok(!artifacts.some((item) => item.item_id === other.id));
  });

  test("keeps working when the sign-in is renewed while it runs", async () => {
    microsoft.token = "fake-token-two";
    await refused("onedrive_list_artifacts", {}, /did not accept .* sign-in/);
    signIn("fake-token-two");
    await good("onedrive_list_artifacts", {});
  });

  test("asks the user to sign in when there is no sign-in, and recovers", async () => {
    rmSync(settings);
    await refused("onedrive_list_artifacts", {}, /sign in/);
    writeFileSync(settings, "OTHER=1\n");
    await refused("onedrive_list_artifacts", {}, /sign in/);
    signIn(TOKEN);
    await good("onedrive_list_artifacts", {});
  });

  test("says so when the settings file can't be read", { skip: process.getuid() === 0 && "root can read everything" }, async () => {
    chmodSync(settings, 0o000);
    try {
      await refused("onedrive_list_artifacts", {}, /could not read .* sign-in/);
    } finally {
      chmodSync(settings, 0o600);
    }
  });

  test("gives a clear answer when Microsoft refuses, fails or is busy", async () => {
    for (const [status, expected] of [[403, /does not allow this/], [423, /locked/], [500, /had a problem/], [507, /full/]]) {
      microsoft.next = [[status, {}]];
      await refused("onedrive_list_artifacts", {}, expected);
    }
    microsoft.next = ["drop"];
    await refused("onedrive_list_artifacts", {}, /could not reach OneDrive/);
    microsoft.next = [[200, "<html>sign in to the wifi</html>"]];
    await refused("onedrive_list_artifacts", {}, /unexpected reply/);
    microsoft.next = [[429, {}, { "retry-after": "1" }]];
    await good("onedrive_list_artifacts", {});
  });

  test("answers several calls at once, each with its own result", async () => {
    const names = Array.from({ length: 10 }, (_, n) => `at once ${n}.md`);
    const saved = await Promise.all(names.map((name) => good("onedrive_save_artifact", { name, content_text: name })));
    const read = await Promise.all(saved.map(({ item_id }) => good("onedrive_read_artifact", { item_id })));
    assert.deepEqual(read.map((item) => item.content), names);
  });

  test("survives a broken message", async () => {
    server.send("this is not JSON");
    await good("onedrive_list_artifacts", {});
  });

  test("talked only to Microsoft, and wrote no tokens or file names to its log", () => {
    assert.deepEqual([...new Set(microsoft.requests.map((request) => request.host))].sort(), ["download.example", "graph.microsoft.com", "upload.example"]);
    assert.deepEqual(server.noise, []);
    assert.doesNotMatch(server.stderr, /fake-token|\.docx|\.pdf|\.md/);
  });

  test("stops by itself when the app closes", async () => {
    await server.stop();
  });

  test("explains a missing or wrong setting instead of hanging", async () => {
    for (const env of [{}, { HERMES_HOME: "relative/folder" }]) {
      await assert.rejects(Server.start(ONEDRIVE, { env: cleanEnv(env) }), /HERMES_HOME must be the full path/);
    }
  });
});
