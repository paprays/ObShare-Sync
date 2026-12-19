"use strict";
// 在已打开的 Obsidian 中运行。只编辑新标签内的临时笔记和指定的飞书测试文档。
const fs = require("node:fs");
const path = require("node:path");
const os = require("node:os");
const vm = require("node:vm");
const { webcrypto, randomUUID } = require("node:crypto");
const { TextEncoder } = require("node:util");
const { setTimeout: wait } = require("node:timers/promises");

const original = "# ObShare Sync 扩展测试\n\n两篇笔记独立同步。\n保留测试文档，不更改分享权限。\n飞书回写成功。\n";
const addition = "编辑器输入：中文 🚀\n";
const edited = original + addition;
const draft = "未保存的输入";
const approved = new Set([original, edited, edited + draft]);
let active = false;

async function run(app, requestUrl, id, report) {
  const { vault, workspace } = app;
  const client = app.plugins.plugins.obshare?.feishuClient;
  const filename = "ObShare-editor-check-" + randomUUID() + ".md";
  const log = () => fs.writeFileSync(report.log, JSON.stringify(report, null, 2), { mode: 0o600 });
  const step = name => { report.phase = name; log(); };
  const check = (ok, message) => { if (!ok) throw new Error(message); };
  const until = async predicate => {
    for (let i = 0; i < 100; i++) {
      if (await predicate()) return;
      await wait(80);
    }
    throw new Error("等待编辑器或磁盘更新超时");
  };
  let leaf, file, view, editor, api, block, revision;
  const owns = () => file && leaf?.view === view && view?.file === file &&
    view?.editor === editor && file.path === filename && vault.getFileByPath(filename) === file;
  const verify = () => check(owns() && view.getMode() === "source", "测试页已切换或关闭");
  const settled = async text => until(async () => {
    verify();
    return editor.getValue() === text && await vault.read(file) === text;
  });
  const before = workspace.activeLeaf;
  const base = "https://open.feishu.cn/open-apis/docx/v1/documents/" + id;
  let restoring = false;
  async function send(req) {
    const url = new URL(req.url);
    const endpoint = url.origin + url.pathname;
    if (req.method === "GET") {
      check(endpoint === base || endpoint === base + "/blocks", "测试范围外的读取");
    } else {
      const requests = JSON.parse(req.body).requests;
      check(req.method === "PATCH" && endpoint === base + "/blocks/batch_update" &&
        requests.length === 1 && requests[0].block_id === block &&
        +url.searchParams.get("document_revision_id") === revision, "文档版本或代码块已变化");
      const elements = requests[0].update_text_elements.elements;
      const text = elements[0]?.text_run?.content;
      check(elements.length === 1 && text === (restoring ? original : edited), "拒绝上传测试范围外的内容");
      if (!restoring) {
        verify();
        check(editor.getValue() === edited && await vault.read(file) === edited, "笔记内容已变化");
      }
    }
    const res = await requestUrl(req);
    if (res.status === 200 && res.json.code === 0) {
      if (endpoint === base) check(res.json.data.document.title === "ObShare Sync 编辑器测试", "测试文档标题不匹配");
      if (req.method === "PATCH") {
        revision = res.json.data.document_revision_id;
        report.writes++;
        log();
      }
    }
    return res;
  }
  const snapshot = async () => api.read(id, await api.revision(id));
  async function restore() {
    const current = await snapshot();
    check(current.block === block, "原代码块已变更");
    if (current.text === original) { report.restored = true; return; }
    check(current.text === edited && current.rev === revision, "飞书文档有新修改，未覆盖");
    restoring = true;
    await api.write(id, current, original, async () => {});
    report.restored = (await snapshot()).text === original;
    check(report.restored, "飞书恢复后核对失败");
  }
  try {
    step("检查真实编辑器环境");
    check(workspace.layoutReady && vault.getName() === "Obsidian Vault" && typeof vault.process === "function", "未连接到目标库");
    check(client?.baseUrl === "https://open.feishu.cn/open-apis" && typeof requestUrl === "function" && /^[A-Za-z0-9]+$/.test(id), "飞书客户端不可用");
    const host = { Plugin: class {}, PluginSettingTab: class {}, Modal: class {}, requestUrl: send };
    // 编辑器、计时器与网络回调在同一渲染进程上下文中执行。
    const entry = path.join(__dirname, "obshare-sync/main.js");
    const source = fs.readFileSync(entry, "utf8");
    const load = vm.compileFunction(source + "\nmodule.exports.Client = FeishuApiClient; return module.exports;",
      ["module", "require", "crypto", "TextEncoder", "setTimeout"], { filename: entry });
    const Sync = load({}, n => { check(n === "obsidian", "未知模块"); return host; }, webcrypto, TextEncoder, setTimeout);
    api = new Sync.Client();
    api.getAccessToken = () => client.getAccessToken();
    const plugin = new Sync();
    Object.assign(plugin, { app, api, client: () => api, state: { pairs: [], auto: false }, save() {} });
    const pair = { id, path: filename };
    step("打开临时编辑页");
    file = await vault.create(filename, original);
    report.note = filename;
    leaf = workspace.getLeaf("tab");
    await leaf.openFile(file, {active:true, state:{mode:"source"}});
    view = leaf.view;
    editor = view.editor;
    check(editor && view.getViewType() === "markdown", "未取得真实 Markdown 编辑器");
    verify();
    await settled(original);
    step("输入、撤销、重做、自动保存");
    editor.setCursor(editor.offsetToPos(original.length));
    editor.replaceSelection(addition);
    check(editor.getValue() === edited, "编辑结果不一致");
    editor.undo();
    check(editor.getValue() === original, "撤销失败");
    editor.redo();
    check(editor.getValue() === edited, "重做失败");
    await settled(edited);
    report.editor = true;
    step("还原本地并核对云端");
    editor.undo();
    await settled(original);
    const initial = await snapshot();
    check(initial.text === original && initial.block, "云端正文不是原测试内容");
    block = initial.block;
    revision = initial.rev;
    await plugin.sync(pair, false);
    check(report.writes === 0 && pair.block === block, "初始绑定不一致");
    step("编辑器保存后上传并回读");
    verify();
    check(editor.getValue() === original, "笔记已变化");
    editor.setCursor(editor.offsetToPos(original.length));
    editor.replaceSelection(addition);
    await settled(edited);
    await plugin.sync(pair, false);
    check((await snapshot()).text === edited, "飞书回读失败");
    report.push = true;
    step("恢复云端原文");
    await restore();
    step("同步读取期间输入未保存文字");
    const read = api.read.bind(api);
    api.read = async (...args) => {
      const remote = await read(...args);
      verify();
      check(editor.getValue() === edited, "测试页发生其他改动");
      editor.setCursor(editor.offsetToPos(edited.length));
      editor.replaceSelection(draft);
      return remote;
    };
    try { await plugin.sync(pair, false); }
    catch (e) { if (/未保存|本地内容刚被修改/.test(e.message)) report.guarded = true; else throw e; }
    finally { api.read = read; }
    verify();
    check(report.guarded && editor.getValue() === edited + draft, "未保存输入没有得到保护");
    editor.undo();
    await settled(edited);
    step("云端回写、光标、选区和磁盘");
    const from = {line:2,ch:0}, to = {line:2,ch:4};
    editor.setSelection(from,to);
    const selected = editor.getSelection();
    check(selected === "两篇笔记", "无法建立测试选区");
    await plugin.sync(pair,false);
    await settled(original);
    await wait(1200);
    verify();
    check(await vault.read(file) === original && editor.getValue() === original, "保存后内容不一致");
    report.pull = true;
    const cursor = editor.getCursor();
    report.cursor = cursor.line === to.line && cursor.ch === to.ch;
    report.selection = editor.getSelection() === selected;
    check(report.cursor && report.selection, "回写改变了光标或选区");
    report.phase = "passed";
  } catch (e) {
    report.failure = /^[一-龥]/.test(e.message) ? e.message.slice(0,70) : e.name;
    report.line = e.stack?.match(/(?:editor-check\.cjs|main\.js):\d+:\d+/)?.[0];
  } finally {
    if (report.writes && !report.restored) {
      try { await restore(); } catch { report.restored = false; }
    }
    try {
      if (owns() && editor && approved.has(editor.getValue()) && approved.has(await vault.read(file))) {
        const wasActive = workspace.activeLeaf === leaf;
        if (owns() && approved.has(editor.getValue())) leaf.detach();
        if (wasActive && before && before !== leaf) workspace.setActiveLeaf(before, { focus:false });
        await wait(500);
        if (vault.getFileByPath(filename) === file && file.path === filename &&
            !workspace.getLeavesOfType("markdown").some(l => l.view.file === file) && approved.has(await vault.read(file))) {
          await vault.trash(file, false);
          report.cleaned = true;
        }
      }
    } catch { report.cleaned = false; }
    report.done = true;
    log();
  }
}

exports.start = (app, requestUrl, id) => {
  if (active) throw new Error("已有测试正在运行");
  const log = path.join(fs.mkdtempSync(path.join(os.tmpdir(),"obshare-editor-")), "report.json");
  const report = { log, writes:0, done:false };
  active = true;
  run(app, requestUrl, id, report).finally(() => { active = false; });
  return log;
};
