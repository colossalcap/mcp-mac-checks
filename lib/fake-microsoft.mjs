// A small stand-in for the parts of Microsoft Graph that the OneDrive server uses. It keeps files in memory.
import { createServer } from "node:http";

const FOLDER = { id: "FOLDER1", name: "Test App", folder: {} };
export const TOKEN = "fake-token-one";

export async function fakeMicrosoft() {
  const files = new Map();
  const sessions = new Map();
  const state = { files, token: TOKEN, requests: [], next: [], origin: "" };
  let count = 0;
  let clock = Date.parse("2026-01-01T00:00:00Z");

  const describe = (file) => {
    const now = file.versions[0];
    return {
      id: file.id,
      name: file.name,
      size: now.bytes.length,
      cTag: now.tag,
      lastModifiedDateTime: now.time,
      webUrl: `https://files.example/${file.id}`,
      parentReference: { id: file.parent },
      file: {},
    };
  };
  const store = (file, bytes) => {
    count += 1;
    clock += 60_000;
    file.versions.unshift({ id: `${file.versions.length + 1}.0`, bytes, tag: `"tag-${count}"`, time: new Date(clock).toISOString() });
    return describe(file);
  };
  state.add = (name, bytes, parent = FOLDER.id) => {
    const file = { id: `ITEM${files.size + 1}`, name, parent, versions: [] };
    files.set(file.id, file);
    return store(file, Buffer.from(bytes));
  };
  /** The user edits the file in OneDrive. */
  state.edit = (id, bytes) => store(files.get(id), Buffer.from(bytes));
  state.bytes = (id) => files.get(id).versions[0].bytes;

  function answer(method, url, headers, body) {
    const path = decodeURIComponent(url.pathname);
    const host = headers["x-meant-for"];
    if (host === "upload.example") {
      if (headers.authorization) return [500, {}];
      const session = sessions.get(path);
      if (!session) return [404, {}];
      if (method === "DELETE") return sessions.delete(path), [204];
      if (method === "PUT") {
        const [, from, to, total] = /^bytes (\d+)-(\d+)\/(\d+)$/.exec(headers["content-range"]).map(Number);
        if (from !== session.got || to - from + 1 !== body.length) return [416, {}];
        session.pieces.push(body);
        session.got += body.length;
        if (session.got < total || session.wait) return [202, {}];
      }
      sessions.delete(path);
      return session.finish(Buffer.concat(session.pieces));
    }
    if (host === "download.example") return headers.authorization ? [500, {}] : [200, files.get(path.slice(1)).versions[0].bytes];
    if (host !== "graph.microsoft.com") return [500, { unexpected: host }];
    if (headers.authorization !== `Bearer ${state.token}`) return [401, {}];

    const open = (finish, wait) => {
      const address = `/session-${++count}`;
      sessions.set(address, { pieces: [], got: 0, wait, finish });
      return [200, { uploadUrl: `https://upload.example${address}` }];
    };
    const route = path.replace("/v1.0/me/drive", "");
    if (route === "/special/approot") return [200, FOLDER];
    if (route === `/items/${FOLDER.id}/children`) return [200, { value: [...files.values()].filter((file) => file.parent === FOLDER.id).map(describe) }];
    const created = /^\/items\/FOLDER1:\/(.+):\/createUploadSession$/.exec(route);
    if (created) {
      const taken = [...files.values()].some((file) => file.name.toLowerCase() === created[1].toLowerCase());
      return taken ? [409, {}] : open((bytes) => [201, state.add(created[1], bytes)]);
    }
    const [, id, rest = ""] = /^\/items\/([^/]+)(\/.*)?$/.exec(route) ?? [];
    const file = files.get(id);
    if (!file) return [404, {}];
    if (rest === "") return [200, describe(file)];
    if (rest === "/content") return [302, undefined, { location: `https://download.example/${id}` }];
    if (rest === "/createUploadSession") {
      if (headers["if-match"] !== file.versions[0].tag) return [412, {}];
      return open((bytes) => [200, store(file, bytes)], true);
    }
    if (rest === "/versions") return [200, { value: file.versions.map((version) => ({ id: version.id, size: version.bytes.length, lastModifiedDateTime: version.time })) }];
    const restored = /^\/versions\/([^/]+)\/restoreVersion$/.exec(rest);
    if (restored) {
      const old = file.versions.find((version) => version.id === restored[1]);
      return old ? (store(file, old.bytes), [204]) : [404, {}];
    }
    if (rest === "/createLink") {
      const asked = JSON.parse(body);
      return [201, { id: "link1", expirationDateTime: asked.expirationDateTime, link: { type: asked.type, scope: asked.scope, webUrl: `https://files.example/s/${id}` } }];
    }
    return [400, {}];
  }

  const server = createServer(async (request, response) => {
    const parts = [];
    for await (const part of request) parts.push(part);
    const url = new URL(request.url, "http://127.0.0.1");
    state.requests.push({ method: request.method, host: request.headers["x-meant-for"], path: url.pathname });
    // `next` holds answers that a check wants instead of the usual ones: a status, or "drop" to break the connection.
    const forced = state.next.shift();
    if (forced === "drop") return request.socket.destroy();
    const [status, body, headers = {}] = forced ?? answer(request.method, url, request.headers, Buffer.concat(parts));
    if (body === undefined) return response.writeHead(status, headers).end();
    const bytes = Buffer.isBuffer(body) ? body : Buffer.from(typeof body === "string" ? body : JSON.stringify(body));
    response.writeHead(status, { "content-type": "application/json", ...headers }).end(bytes);
  });
  await new Promise((done) => server.listen(0, "127.0.0.1", done));
  state.address = `http://127.0.0.1:${server.address().port}`;
  state.close = () => (server.closeAllConnections(), server.close());
  return state;
}
