// Starts a server from npm the way a desktop assistant does (npx over stdio) and talks MCP to it.
import { spawn } from "node:child_process";
import { mkdtempSync, rmSync } from "node:fs";
import { homedir, tmpdir } from "node:os";
import { delimiter, dirname, join } from "node:path";
import { pathToFileURL } from "node:url";
import { after } from "node:test";

export const ONEDRIVE = `onedrive-app-folder-mcp@${process.env.ONEDRIVE_VERSION || "next"}`;
export const ACADEMIC = `academic-research-mcp@${process.env.ACADEMIC_VERSION || "next"}`;
export const NODE_MAJOR = Number(process.versions.node.split(".")[0]);
export const ON_MAC = process.platform === "darwin";

const nodeFolder = dirname(process.execPath);
export const NPX = join(nodeFolder, "npx");
const REDIRECT = pathToFileURL(join(import.meta.dirname, "redirect.mjs")).href;

// Its own empty npm cache, so the first start really downloads the package.
const cache = mkdtempSync(join(tmpdir(), "npm-cache-"));
const stopped = new Set();
after(() => {
  for (const child of stopped) child.kill("SIGKILL");
  rmSync(cache, { recursive: true, force: true });
});

/** Only what an app started from the Dock or Finder has, plus the folder Node is in. Nothing from the CI machine leaks in. */
export function cleanEnv(extra = {}) {
  const env = { PATH: [nodeFolder, "/usr/bin", "/bin", "/usr/sbin", "/sbin"].join(delimiter), npm_config_cache: cache, npm_config_update_notifier: "false" };
  for (const name of ["HOME", "USER", "LOGNAME", "SHELL", "TMPDIR", "HTTPS_PROXY", "NODE_EXTRA_CA_CERTS", "NODE_USE_ENV_PROXY"]) {
    if (process.env[name]) env[name] = process.env[name];
  }
  return { ...env, ...extra };
}

/** Makes the server's requests go to a stand-in on this computer. Requests to any other address fail. */
export const redirected = (address) => ({ NODE_OPTIONS: `--import=${REDIRECT}`, CHECK_STAND_IN: address });

/** Runs a command to its end. */
export function run(command, args, { env = cleanEnv(), cwd = homedir(), timeoutMs = 180_000 } = {}) {
  return new Promise((done) => {
    const child = spawn(command, args, { env, cwd, stdio: ["ignore", "pipe", "pipe"] });
    let stdout = "";
    let stderr = "";
    child.stdout.on("data", (data) => (stdout += data));
    child.stderr.on("data", (data) => (stderr += data));
    const timer = setTimeout(() => child.kill("SIGKILL"), timeoutMs);
    child.on("error", (error) => done({ code: null, stdout, stderr: String(error) }));
    child.on("close", (code) => (clearTimeout(timer), done({ code, stdout, stderr })));
  });
}

export class Server {
  #next = 1;
  #waiting = new Map();
  #rest = "";
  stderr = "";
  /** Anything on stdout that isn't an MCP message. It would break a client. */
  noise = [];

  static async start(name, { env = cleanEnv(), cwd = homedir() } = {}) {
    const server = new Server();
    server.child = spawn(NPX, ["-y", name], { env, cwd, stdio: "pipe" });
    stopped.add(server.child);
    server.exited = new Promise((done) => server.child.on("close", (code, signal) => done({ code, signal })));
    server.exited.then(() => {
      stopped.delete(server.child);
      for (const { fail } of server.#waiting.values()) fail(new Error(`The server stopped. It said: ${server.stderr.slice(-500)}`));
    });
    server.child.on("error", () => undefined);
    server.child.stdin.on("error", () => undefined);
    server.child.stderr.on("data", (data) => (server.stderr += data));
    server.child.stdout.setEncoding("utf8").on("data", (data) => server.#read(data));
    server.info = await server.request("initialize", { protocolVersion: "2025-06-18", capabilities: {}, clientInfo: { name: "mac-checks", version: "1.0.0" } }, 180_000);
    server.send({ jsonrpc: "2.0", method: "notifications/initialized" });
    return server;
  }

  #read(data) {
    const lines = (this.#rest + data).split("\n");
    this.#rest = lines.pop();
    for (const line of lines.filter(Boolean)) {
      let message;
      try {
        message = JSON.parse(line);
      } catch {
        this.noise.push(line);
        continue;
      }
      this.#waiting.get(message.id)?.done(message);
      this.#waiting.delete(message.id);
    }
  }

  send(message) {
    this.child.stdin.write(`${typeof message === "string" ? message : JSON.stringify(message)}\n`);
  }

  async request(method, params = {}, timeoutMs = 120_000) {
    const id = this.#next++;
    const reply = new Promise((done, fail) => {
      const timer = setTimeout(() => fail(new Error(`No answer to ${method} after ${timeoutMs / 1000} s`)), timeoutMs);
      this.#waiting.set(id, { done: (value) => (clearTimeout(timer), done(value)), fail: (error) => (clearTimeout(timer), fail(error)) });
    });
    this.send({ jsonrpc: "2.0", id, method, params });
    const message = await reply;
    if (message.error) throw Object.assign(new Error(message.error.message), { code: message.error.code });
    return message.result;
  }

  /** What the assistant would see. A refusal by the protocol counts as an error too. */
  async call(name, args = {}, timeoutMs) {
    try {
      const result = await this.request("tools/call", { name, arguments: args }, timeoutMs);
      const text = result.content.map((part) => part.text ?? "").join("\n");
      return { failed: result.isError === true, text, data: parse(text) };
    } catch (error) {
      if (error.code === undefined) throw error;
      return { failed: true, text: error.message, data: undefined };
    }
  }

  /** Closes the connection, as an assistant does when it quits. */
  async stop() {
    this.child.stdin.end();
    const late = Symbol();
    const result = await Promise.race([this.exited, new Promise((done) => setTimeout(done, 15_000, late).unref())]);
    if (result === late) throw new Error("The server was still running 15 s after its connection was closed");
    return result;
  }
}

function parse(text) {
  try {
    return JSON.parse(text);
  } catch {
    return undefined;
  }
}
