// Exercise the bundled UI's public host callbacks and controls with delayed MCP replies.
const assert = require("assert").strict;
const fs = require("fs");
const path = require("path");
const vm = require("vm");

function element() {
  const classes = new Set(["hidden"]);
  return {
    style: {}, dataset: {}, textContent: "", innerHTML: "",
    addEventListener() {}, setAttribute() {}, replaceChildren() {}, remove() {},
    querySelectorAll: () => [],
    classList: {
      add: (key) => classes.add(key),
      remove: (key) => classes.delete(key),
      contains: (key) => classes.has(key),
      toggle: (key, on) => on ? classes.add(key) : classes.delete(key),
    },
  };
}

async function main() {
  const elements = new Map();
  const get = (id) => {
    if (!elements.has(id)) elements.set(id, element());
    return elements.get(id);
  };
  let host, poll, sync, unblock;
  const requested = [];
  const turn = () => new Promise((resolve) => setImmediate(resolve));
  const preview = (name) => ({
    hasDocument: true, fileInfo: { name, path: name }, docKind: "inspector",
    inspectorType: "text", bodyText: name, stats: { lineCount: 1, charCount: name.length },
  });
  class App {
    constructor() { host = this; }
    async connect() {}
    getHostCapabilities() { return {}; }
    getHostContext() {}
    async callServerTool({ name, arguments: args }) {
      if (name === "app_check_external_open") return { structuredContent: sync };
      assert.equal(name, "app_get_doc_bundle");
      requested.push(args.file_path);
      if (args.file_path === "slow.md") await new Promise((resolve) => { unblock = resolve; });
      return { structuredContent: { ...preview(args.file_path), externalSeq: 99 } };
    }
  }
  const window = { __McpExtApps: { App }, parent: {}, addEventListener() {} };
  const document = { body: element(), getElementById: get, querySelectorAll: () => [] };
  vm.runInNewContext(fs.readFileSync(path.join(__dirname, "../ui/app_logic.js"), "utf8"), {
    window, document, queueMicrotask, clearTimeout() {},
    setTimeout(fn) { if (fn.name === "tick") poll = fn; },
  });
  await turn();
  const result = (name, seq) => host.ontoolresult({
    structuredContent: { ...preview(name), openRequestSeq: seq, externalSeq: seq },
  });
  async function signal(seq, name) {
    sync = { activeFile: "old.md", externalOpenFile: name, externalSeq: seq };
    await poll();
    await turn();
  }
  await result("slow.md", 1);
  await turn();
  await signal(2, "middle.md");
  await signal(3, "latest.md");
  assert.deepEqual(requested, ["slow.md"]);
  unblock();
  await turn();
  assert.deepEqual(requested, ["slow.md", "latest.md"]);
  assert.equal(get("ws-cur-filename").textContent, "latest.md");
  await result("middle.md", 2); // A late host reply must not reverse the poll.
  await turn();
  assert.equal(requested.length, 2);

  get("ws-edit-backdrop").classList.remove("hidden");
  await signal(4, "first.tex");
  await signal(5, "last.tex");
  assert.equal(requested.length, 2);
  get("ws-edit-cancel-btn").onclick();
  await signal(5, "last.tex");
  assert.equal(get("ws-cur-filename").textContent, "last.tex");

  const slow = host.ontoolresult({ structuredContent: preview("slow.md") });
  await turn();
  const skipped = host.ontoolresult({ structuredContent: preview("skipped.txt") });
  const latest = host.ontoolresult({ structuredContent: preview("latest.txt") });
  unblock();
  await Promise.all([slow, skipped, latest]);
  assert.deepEqual(requested.slice(-2), ["slow.md", "latest.txt"]);
  assert.equal(get("ws-cur-filename").textContent, "latest.txt");
  assert.ok(get("ws-canvas-host").innerHTML.includes("latest.txt"));
  assert.equal(get("ws-loading").classList.contains("active"), false);
  console.log("[PASS] Busy polling, sequence ordering, edit deferral and latest document rendering");
}

main().catch((err) => { console.error(err); process.exitCode = 1; });
