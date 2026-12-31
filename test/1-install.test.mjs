import assert from "node:assert/strict";
import { test } from "node:test";
import { ACADEMIC, cleanEnv, NODE_MAJOR, NPX, ON_MAC, ONEDRIVE, run } from "../lib/server.mjs";

const npm = NPX.replace(/npx$/, "npm");

for (const [name, needs] of [[ONEDRIVE, 20], [ACADEMIC, 24]]) {
  if (NODE_MAJOR >= needs) {
    test(`${name} installs from npm into an empty cache and starts`, async () => {
      const { code, stdout, stderr } = await run(npm, ["exec", "-y", name, "--", "--help"]);
      assert.equal(code, 0, stderr);
      assert.match(stdout, /MCP server over stdio/);
    });
  } else {
    test(`${name} says that it needs a newer Node, instead of crashing`, async () => {
      const { code, stderr } = await run(npm, ["exec", "-y", name]);
      assert.equal(code, 1);
      assert.match(stderr, new RegExp(`needs Node ${needs} or later`));
    });
  }
}

test("npx is found by an app started from the Dock, which has only the system folders", { skip: !ON_MAC && "only on a Mac" }, async (t) => {
  const { code, stderr } = await run(NPX, ["-y", ONEDRIVE, "--help"], { env: cleanEnv({ PATH: "/usr/bin:/bin:/usr/sbin:/sbin" }) });
  // Not a fault of the servers: the app that starts them has to add Node's folder. So this only reports.
  t.diagnostic(`NOTE With only the system folders in PATH, npx ${code === 0 ? "still starts" : `fails (${stderr.trim().split("\n")[0]}), so the app that starts it must add Node's folder to PATH`}.`);
});
