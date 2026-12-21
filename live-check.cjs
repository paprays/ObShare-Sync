"use strict";
// 仅从已运行的 Obsidian CLI 显式调用。测试不接受已有文档 ID。
const fs = require("node:fs/promises");
const path = require("node:path");
const os = require("node:os");
const vm = require("node:vm");
const { webcrypto, randomUUID } = require("node:crypto");
const { TextEncoder } = require("node:util");
const base = "https://open.feishu.cn/open-apis/docx/v1/documents";
const report = { steps: [], requests: 0, writes: 0 };

function check(ok, message) {
  if (!ok) {
    report.failure = message;
    throw new Error(message);
  }
}

async function test(client, requestUrl, resumeTitle) {
  const dir = await fs.mkdtemp(path.join(os.tmpdir(), "obshare-live-"));
  report.directory = dir;
  const saveReport = () => fs.writeFile(path.join(dir, "report.json"), JSON.stringify(report, null, 2), { mode: 0o600 });
  const file = { path: "test.md", extension: "md" };
  const note = path.join(dir, file.path);
  const local = value => fs.writeFile(note, value, "utf8");
  const read = () => fs.readFile(note, "utf8");
  const initial = "---\ntags: [test]\n---\n# ObShare Sync 测试\n\n- [ ] 上传 🚀\n[[虚构链接]]\n\n```js\n1 + 1\n```\n";
  await local(initial);
  let id, tick, saved;
  const files = new Map([[file.path, file]]);
  const app = {
    workspace: { onLayoutReady(fn) { fn(); }, getLeavesOfType: () => [] },
    loadLocalStorage: () => saved,
    saveLocalStorage(key, value) { saved = JSON.parse(JSON.stringify(value)); },
    vault: {
      configDir:dir,
      adapter: {
        exists: p=>fs.access(p).then(()=>true,()=>false), mkdir:p=>fs.mkdir(p),
        read:p=>fs.readFile(p,"utf8"), write:(p,t)=>fs.writeFile(p,t,{flag:"wx",mode:0o600})
      },
      on() {},
      getFileByPath: p => files.get(p),
      async read(f) { check(f === file, "unexpected note"); return read(); },
      async process(f, update) { check(f === file, "unexpected write"); await local(update(await read())); },
      async create(p, text) {
        check(/^test\.feishu-conflict-\d+\.md$/.test(p), "unexpected conflict path");
        await fs.writeFile(path.join(dir, p), text, { flag: "wx" });
        files.set(p, { path: p });
      }
    }
  };

  async function send(method, url, body) {
    const dest = new URL(url);
    const root = "/open-apis/docx/v1/documents";
    if (!id) {
      check(method === "POST" && url === base && report.requests === 0, "only one document creation allowed");
    } else {
      const suffix = dest.pathname.slice((root + "/" + id).length);
      check(dest.origin === "https://open.feishu.cn" && dest.pathname === root + "/" + id + suffix &&
        ((method === "GET" && ["", "/blocks"].includes(suffix)) ||
        (method === "POST" && suffix === "/blocks/" + id + "/children") ||
        (method === "PATCH" && /^\/blocks\/[a-zA-Z0-9_-]+$/.test(suffix))), "request outside test document");
    }
    report.requests++;
    if (method !== "GET") report.writes++;
    const response = await requestUrl({
      url, method, body, throw: false,
      headers: { Authorization: "Bearer " + await client.getAccessToken(), "Content-Type": "application/json; charset=utf-8" }
    });
    const result = response.json;
    report.http = response.status;
    report.code = result?.code;
    check(response.status === 200 && result?.code === 0, "Feishu request failed");
    return response;
  }

  const host = {
    Plugin: class { addCommand() {} addSettingTab() {} registerEvent() {} registerInterval() {} },
    Modal: class {}, PluginSettingTab: class {},
    Notice: class { constructor() { report.notices = (report.notices || 0) + 1; } },
    requestUrl: ({ method, url, body }) => send(method, url, body)
  };
  const runtime = {
    module: {}, require(name) { check(name === "obsidian", "unexpected dependency"); return host; },
    crypto: webcrypto, TextEncoder, setTimeout,
    window: { setInterval(fn, ms) { check(ms === 60000, "wrong interval"); tick = fn; return 1; } }
  };
  const source = await fs.readFile(path.join(__dirname, "obshare-sync/main.js"), "utf8");
  new vm.Script(source + "\nmodule.exports.Client = FeishuApiClient;").runInNewContext(runtime);
  const Sync = runtime.module.exports;
  function start() {
    const plugin = new Sync();
    plugin.app = app;
    plugin.onload();
    const api = new Sync.Client();
    // 请求由宿主认证，测试实例不接触应用密钥。
    api.getAccessToken = async () => null;
    plugin.api = api;
    plugin.client = () => api;
    return plugin;
  }
  let plugin = start();
  check(!plugin.state.auto && plugin.state.pairs.length === 0, "expected isolated local state");
  if (resumeTitle !== undefined) {
    check(/^ObShare Sync 隔离测试 [a-f0-9]{8}$/.test(resumeTitle), "invalid test title");
    report.stage = "find test document";
    report.title = resumeTitle;
    await saveReport();
    const response = await requestUrl({
      url: "https://open.feishu.cn/open-apis/drive/v1/files", method: "GET", throw: false,
      headers: { Authorization: "Bearer " + await client.getAccessToken() }
    });
    const result = response.json;
    check(response.status === 200 && result?.code === 0 && Array.isArray(result.data?.files), "cannot verify test document");
    const matches = result.data.files.filter(f => f.name === resumeTitle && f.type === "docx");
    check(matches.length === 1, "no unique test document; no new document created");
    id = matches[0].token;
  } else {
    report.stage = "create";
    report.title = "ObShare Sync 隔离测试 " + randomUUID().slice(0, 8);
    await saveReport();
    const created = await send("POST", base, JSON.stringify({ title: report.title }));
    id = created.json.data?.document?.document_id;
  }
  check(typeof id === "string" && /^[a-zA-Z0-9_-]+$/.test(id), "missing created document ID");
  report.url = "https://feishu.cn/docx/" + id;
  report.steps.push(resumeTitle ? "found" : "created");
  await saveReport();
  let pair = { path: file.path, id };
  async function remote() {
    const rev = await plugin.api.revision(id);
    return plugin.api.read(id, rev);
  }
  if (resumeTitle) {
    const current = await remote();
    check(!current.text || current.text === initial, "document already edited; stopped before writing");
  }
  async function editCloud(content) {
    const current = await remote();
    check(current.rev === pair.rev && current.block === pair.block, "document changed outside run");
    const query = "?document_revision_id=" + current.rev + "&client_token=" + randomUUID();
    await send("PATCH", base + "/" + id + "/blocks/" + current.block + query,
      JSON.stringify({ update_text_elements: { elements: [{ text_run: { content } }] } }));
  }
  async function poll() {
    tick();
    while (plugin.busy) await new Promise(resolve => setTimeout(resolve, 40));
  }
  report.stage = "first upload";
  await plugin.sync(pair, false);
  check((await remote()).text === initial && pair.block, "source did not round trip");
  report.steps.push("markdown upload");
  report.stage = "local edit";
  const block = pair.block;
  const edited = initial + "\n本地追加一行。\n";
  await local(edited);
  await plugin.sync(pair, false);
  check((await remote()).text === edited && pair.block === block, "local edit mismatch");
  report.steps.push("same-block update");
  report.stage = "remote edit";
  const cloud = edited + "飞书端编辑。\n";
  await editCloud(cloud);
  plugin.state.auto = true;
  plugin.save();
  plugin.onunload();
  plugin = start();
  pair = plugin.state.pairs[0];
  await poll();
  check(await read() === cloud, "poll did not pull remote edit");
  report.steps.push("pull after restart");
  report.stage = "idle poll";
  const count = report.requests;
  await poll();
  check(report.requests === count + 1, "idle poll did not use only metadata");
  report.steps.push("idle");
  report.stage = "conflict";
  const left = cloud + "本地独立改动\n";
  const right = cloud + "飞书独立改动\n";
  await local(left);
  await editCloud(right);
  const writes = report.writes;
  await poll();
  check(pair.conflict && await read() === left && (await remote()).text === right &&
    await fs.readFile(path.join(dir, pair.conflict.path), "utf8") === right, "conflict did not preserve both");
  report.conflict = pair.conflict.path;
  const paused = report.requests;
  await poll();
  check(report.requests === paused && report.writes === writes, "conflict not paused");
  report.steps.push("conflict copy", "auto paused");
  report.stage = "resume";
  await local(right);
  await plugin.sync(pair, false);
  check(!pair.conflict && report.writes === writes, "manual resolution failed");
  const final = right + "本地独立改动\n双向同步实测完成。\n";
  await local(final);
  await poll();
  const last = await remote();
  check(last.text === final && last.block === block && last.rev === pair.rev && await read() === final, "final verification failed");
  report.rev = last.rev;
  report.steps.push("manual resolution", "auto push", "final readback");
  plugin.onunload();
  report.stage = "passed";
}

exports.run = async (app, requestUrl, resumeTitle) => {
  if (report.stage) return report;
  report.stage = "preflight";
  try {
    const client = app.plugins.plugins["obshare-sync"]?.client();
    check(typeof client?.getAccessToken === "function" && typeof requestUrl === "function", "host not ready");
    await test(client, requestUrl, resumeTitle);
  } catch (e) {
    report.failure ||= /^(飞书|无法|文档|请使用|原代码块|找不到飞书|代码块)/.test(e.message) ? e.message.slice(0, 90) : e.name;
    report.line = e.stack?.match(/(?:live-check\.cjs|evalmachine\.<anonymous>):\d+:\d+/)?.[0];
  }
  if (report.directory) await fs.writeFile(path.join(report.directory, "report.json"), JSON.stringify(report, null, 2), { mode: 0o600 });
  return report;
};
exports.status = () => report;
