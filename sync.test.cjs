const { test } = require("node:test");
const assert = require("node:assert/strict");
const { readFileSync } = require("node:fs");
const vm = require("node:vm");
const filename = __dirname + "/obshare-sync/main.js";
const script = new vm.Script(readFileSync(filename, "utf8"), { filename });

function setup(local, cloud = null) {
  const files = new Map();
  const docs = new Map();
  function addNote(path, id, local, cloud) {
    const doc = { pair: { path, id }, local, cloud, rev: 1, block: "Code" + id, writes: [] };
    docs.set(id, doc);
    files.set(path, { path, extension: "md", doc });
    return doc;
  }
  const ctx = addNote("资料/测试.md", "Doc1", local, cloud);
  const file = files.get(ctx.pair.path);
  Object.assign(ctx, { addNote, events: {}, notices: [], buttons: {}, commands: {} });
  const ok = data => ({ status: 200, json: { code: 0, data } });
  const iconHost = () => ({ prepend(svg) { this.icon = svg.name; } });
  const api = {
    getIcon(name) {
      return name === ctx.missingIcon ? null : { name, classList: { add() {} }, setAttribute() {} };
    },
    Plugin: class {
      addCommand(cmd) { ctx.commands[cmd.id] = cmd.callback; }
      registerEvent() {}
      registerInterval() {}
      addSettingTab(tab) { ctx.tab = tab; }
      addStatusBarItem() {
        return {
          toggle(visible) { ctx.visible = visible; },
          createEl(tag) {
            assert.equal(tag, "button");
            ctx.button = {
              ...iconHost(), parentElement: this, dataset: {},
              setText(value) { this.text = value; this.icon = null; },
              setAttribute(key, value) { this[key] = value; }
            };
            return ctx.button;
          }
        };
      }
    },
    PluginSettingTab: class {
      constructor(app) { this.app = app; this.containerEl = { empty() {} }; }
    },
    Modal: class {
      constructor() { this.titleEl = ctx.modalTitle = iconHost(); this.contentEl = { createEl() {} }; }
      setTitle(title) { this.title = title; }
      open() { ctx.modal = this.title; }
      close() { ctx.modal = ""; }
    },
    Setting: class {
      constructor() { this.nameEl = iconHost(); }
      setName(name) { this.name = name; return this; }
      setDesc() { return this; }
      addToggle(fn) { fn({ setValue: () => ({ onChange: f => ctx.toggle = f }) }); return this; }
      addText(fn) { fn({ setValue: () => ({ onChange: f => ctx.setAppId = f }), setPlaceholder: () => ({ onChange: f => ctx.input = f }) }); return this; }
      addButton(fn) {
        const button = {
          buttonEl: iconHost(),
          setButtonText(label) { this.label = label; return this; },
          setCta() { return this; }, setWarning() { return this; },
          onClick(f) { ctx.buttons[this.label] = f; }
        };
        fn(button);
        return this;
      }
    },
    SecretComponent: class { setValue() { return this; } onChange(f) { ctx.chooseSecret = f; } },
    Notice: class { constructor(message) { this.messageEl = ctx.notice = iconHost(); ctx.notices.push(message); } },
    async requestUrl({ url, method, body, headers }) {
      const u = new URL(url);
      assert.equal(u.origin, "https://open.feishu.cn");
      if (u.pathname === "/open-apis/auth/v3/tenant_access_token/internal") {
        assert.equal(method, "POST");
        ctx.authCalls = (ctx.authCalls || 0) + 1;
        if (ctx.authUnavailable) return { status: 503 };
        return { status: 200, json: { code: 0, tenant_access_token: "fake", expire: 7200 } };
      }
      assert.equal(headers.Authorization, "Bearer fake");
      const id = u.pathname.split("/")[5];
      const doc = docs.get(id);
      assert.ok(doc, "unknown document " + id);
      const base = "/open-apis/docx/v1/documents/" + id;
      assert.ok(u.pathname.startsWith(base));
      doc.calls = (doc.calls || 0) + 1;
      if (doc.status) return { status: doc.status };
      if (doc.deny) return { status: 403 };
      if (u.pathname === base) {
        assert.equal(method, "GET");
        if (doc.beforeMetadata) doc.beforeMetadata();
        return ok({ document: { document_id: id, revision_id: doc.rev } });
      }
      const version = Number(u.searchParams.get("document_revision_id"));
      const historical = method === "GET" && doc.prior && version === doc.rev - 1;
      if (!historical) assert.equal(version, doc.rev);
      if (method === "GET") {
        assert.equal(u.pathname, base + "/blocks");
        const items = [{ block_type: 1, block_id: id }, { block_type: 2, text: { elements: [] } }];
        const source = historical ? doc.prior : doc.cloud;
        if (source !== null) items.push({
          parent_id: id, block_type: 14, block_id: doc.block,
          code: { style: { language: 39 }, elements: [source.slice(0, 2), source.slice(2)].map(content => ({ text_run: { content } })) }
        });
        if (doc.extra) items.push(doc.extra);
        doc.changeBlocks?.(items);
        return ok({ has_more: !!doc.more, items });
      }
      const payload = JSON.parse(body);
      doc.writes.push(method);
      assert.ok(u.searchParams.get("client_token"));
      if (doc.rejected) return { status: 200, json: { code: 1770021 } };
      if (method === "POST") {
        assert.equal(u.pathname, base + `/blocks/${id}/children`);
        assert.equal(doc.cloud, null);
        const created = payload.children[0];
        assert.equal(created.block_type, 14);
        assert.equal(created.code.style.language, 39);
        doc.cloud = created.code.elements[0].text_run.content;
      } else {
        assert.equal(method, "PATCH");
        assert.equal(u.pathname, base + "/blocks/batch_update");
        assert.equal(payload.requests.length, 1);
        assert.equal(payload.requests[0].block_id, doc.block);
        doc.cloud = payload.requests[0].update_text_elements.elements[0].text_run.content;
      }
      if (doc.corrupt) doc.cloud += "server change";
      if (doc.prior) doc.rev++;
      doc.rev++;
      doc.afterCommit?.();
      return ok({ document_revision_id: doc.rev });
    }
  };
  const runtime = {
    require(name) { assert.equal(name, "obsidian"); return api; },
    module: {}, crypto, TextEncoder, setTimeout: (cb, ms) => { ctx.wait = ms; cb(); },
    Date: class extends Date { static now() { return ctx.now ?? Date.now(); } },
    window: { setInterval(cb, ms) { assert.equal(ms, 60000); ctx.tick = cb; return 1; } }
  };
  script.runInNewContext(runtime);
  const app = {
    loadLocalStorage: () => structuredClone(ctx.saved),
    saveLocalStorage(key, state) { ctx.saved = structuredClone(state); },
    secretStorage: { getSecret: () => "mock-secret-value" },
    workspace: {
      on(event, fn) { ctx.events[event] = fn; },
      onLayoutReady: cb => cb(), getActiveFile: () => file,
      getLeavesOfType: () => ctx.editor === undefined ? [] : [{ view: { file, editor: { getValue: () => ctx.editor } } }]
    },
    vault: {
      on(event, fn) { ctx.events[event] = fn; },
      getFileByPath: path => files.get(path),
      async read(f) { return f.doc ? f.doc.local : f.content; },
      async process(f, fn) { f.doc.beforeProcess?.(); f.doc.local = fn(f.doc.local); },
      async create(path, content) { assert.ok(!files.has(path)); files.set(path, { path, content }); }
    }
  };
  ctx.start = () => {
    const plugin = new runtime.module.exports();
    plugin.app = app;
    plugin.onload();
    return plugin;
  };
  ctx.plugin = ctx.start();
  Object.assign(ctx.plugin.state, { appId: "test", secretName: "test-name" });
  ctx.files = files;
  ctx.sync = () => ctx.plugin.sync(ctx.pair, false);
  ctx.idle = async () => { while (ctx.plugin.busy) await new Promise(resolve => setImmediate(resolve)); };
  return ctx;
}

test("binding creates one Markdown block; round trips source and edits that block only", async () => {
  const md = "---\r\ntags: x\r\n---\r\n# 示例\r\n![[图.png]] [[笔记]]\r\n```js\r\n1\r\n```\r\n";
  const s = setup(md);
  await s.sync();
  assert.equal(s.cloud, md.replaceAll("\r\n", "\n"));
  assert.equal(s.local, md);
  await s.sync();
  s.local += "next";
  await s.sync();
  assert.equal(s.cloud.endsWith("next"), true);
  s.cloud = "# 云端\n新内容\n";
  s.rev++;
  await s.sync();
  assert.equal(s.local, "# 云端\r\n新内容\r\n");
  assert.deepEqual(s.writes, ["POST", "PATCH"]);
  assert.equal(s.saved.pairs.length, 1);
  assert.doesNotMatch(JSON.stringify(s.saved), /mock-secret-value|云端|新内容/);
});

test("initial download, then restart, manual command and optional timer", async () => {
  const s = setup("", "飞书内容");
  await s.sync();
  assert.equal(s.local, "飞书内容");
  const restarted = s.start();
  s.tab.display();
  const count = s.calls;
  s.tick();
  assert.equal(s.calls, count);
  s.toggle(true);
  s.cloud = "定时更新";
  s.rev++;
  s.tick();
  while (restarted.busy) await new Promise(resolve => setImmediate(resolve));
  assert.equal(s.local, "定时更新");
  s.local = "手动修改";
  s.commands.sync();
  while (restarted.busy) await new Promise(resolve => setImmediate(resolve));
  assert.equal(s.cloud, "手动修改");
  assert.deepEqual(s.writes, ["PATCH"]);
  s.events.rename({}, "资料");
  assert.equal(s.saved.pairs.length, 0);
  assert.equal(s.cloud, "手动修改");
});

test("both sides changed: preserve both, pause, confirm local merge, resume", async () => {
  const s = setup("base", "base");
  await s.sync();
  s.local = "local";
  s.cloud = "remote";
  s.rev++;
  s.plugin.state.auto = true;
  s.tick();
  await s.idle();
  assert.equal(s.files.get(s.pair.conflict.path).content, "remote");
  assert.equal(s.local, "local");
  assert.deepEqual(s.writes, []);
  const count = s.calls;
  s.tick();
  await s.idle();
  assert.equal(s.calls, count);
  s.local = "local+remote";
  await s.sync();
  assert.equal(s.modal, "确认已合并冲突");
  s.buttons["提交合并结果"]();
  await s.idle();
  assert.equal(s.cloud, "local+remote");
  assert.equal(s.pair.conflict, undefined);
  assert.equal(s.files.size, 2);
});

test("first binding never overwrites divergent content; stale confirmation cannot publish", async () => {
  const s = setup("A", "B");
  await s.sync();
  assert.equal(s.files.get(s.pair.conflict.path).content, "B");
  await s.sync();
  s.cloud = "B2";
  s.rev++;
  s.buttons["提交合并结果"]();
  await s.idle();
  assert.match(s.notices.at(-1), /确认期间/);
  assert.equal(s.local, "A");
  assert.equal(s.cloud, "B2");
  assert.deepEqual(s.writes, []);
});

test("refuse duplicate bindings, deleted or replaced blocks, extra content, pagination and empty propagation", async () => {
  const s = setup("original", "original");
  await s.sync();
  await assert.rejects(s.plugin.sync({ id: "Doc2", path: s.pair.path }), /已.*绑定/);
  s.extra = { block_type: 2, text: { elements: [{ text_run: { content: "other" } }] } };
  await assert.rejects(s.sync(), /混入其他正文/);
  s.extra = null;
  s.more = true;
  await assert.rejects(s.sync(), /响应不完整/);
  s.more = false;
  s.block = "New";
  await assert.rejects(s.sync(), /被替换/);
  s.block = "CodeDoc1";
  s.cloud = "";
  await assert.rejects(s.sync(), /清空/);
  s.cloud = null;
  await assert.rejects(s.sync(), /已删除/);
  assert.equal(s.local, "original");
  assert.deepEqual(s.writes, []);
});

test("concurrent local changes and unsaved editor text block a pull", async () => {
  const s = setup("same", "same");
  await s.sync();
  s.cloud = "remote";
  s.rev++;
  s.editor = "not saved";
  await assert.rejects(s.sync(), /未保存/);
  s.editor = undefined;
  s.beforeProcess = () => s.local = "just typed";
  await assert.rejects(s.sync(), /本地内容/);
  assert.equal(s.local, "just typed");
  assert.equal(s.cloud, "remote");
});

test("changed revisions, HTTP error, API error or readback mismatch never advance baseline", async () => {
  const s = setup("base", "base");
  await s.sync();
  const hash = s.pair.hash;
  s.local = "edited";
  let count = 0;
  s.beforeMetadata = () => { if (++count === 2) s.rev++; };
  await assert.rejects(s.sync(), /刚被修改/);
  assert.deepEqual(s.writes, []);
  s.deny = true;
  await assert.rejects(s.sync(), /403/);
  s.deny = false;
  s.rejected = true;
  await assert.rejects(s.sync(), /1770021/);
  s.rejected = false;
  s.corrupt = true;
  await assert.rejects(s.sync(), /回读/);
  assert.equal(s.pair.hash, hash);
  assert.equal(s.saved.pairs[0].hash, hash);
  await s.sync();
  assert.ok(s.pair.conflict);
});

test("binding accepts only Feishu docx links, and rejects oversized or empty sources", async () => {
  const s = setup("");
  s.commands.bind();
  s.input("https://other.example/docx/Doc1");
  s.buttons["绑定并同步"]();
  assert.match(s.notices.at(-1), /请粘贴/);
  assert.equal(s.calls, undefined);
  await assert.rejects(s.sync(), /两端都为空/);
  s.local = "x".repeat(100001);
  await assert.rejects(s.sync(), /100000/);
  s.local = "test";
  s.input("https://example.feishu.cn/docx/Doc1?from=copy");
  s.buttons["绑定并同步"]();
  await s.idle();
  assert.equal(s.cloud, "test");
  assert.equal(s.saved.pairs[0].id, "Doc1");
});

test("detaching or disabling auto during sync cancels a pending write", async () => {
  for (const detach of [true, false]) {
    const s = setup("base", "base");
    await s.sync();
    s.plugin.state.auto = true;
    s.local = "pending";
    let calls = 0;
    s.beforeMetadata = () => {
      if (++calls !== 2) return;
      if (detach) s.events.delete({ path: s.pair.path });
      else s.plugin.state.auto = false;
    };
    s.tick();
    await s.idle();
    assert.equal(s.cloud, "base");
    assert.deepEqual(s.writes, []);
    assert.equal(s.plugin.state.pairs.length, detach ? 0 : 1);
  }
});

test("unchanged automatic checks fetch only metadata; intervening Feishu revision is saved", async () => {
  const s = setup("base", "base");
  await s.sync();
  const count = s.calls;
  s.plugin.state.auto = true;
  s.tick();
  await s.idle();
  assert.equal(s.calls, count + 1);
  s.local = "new local";
  s.prior = "edited by a colleague during upload";
  s.tick();
  await s.idle();
  assert.equal(s.files.get(s.pair.conflict.path).content, s.prior);
  assert.equal(s.local, "new local");
  assert.ok(s.saved.pairs[0].conflict);
});

test("two simultaneous triggers perform a single upload; busy guard clears on network failure", async () => {
  const s = setup("original", "original");
  await s.sync();
  s.plugin.state.auto = true;
  s.local = "pending";
  s.beforeMetadata = () => { throw new Error("offline"); };
  s.tick();
  await s.idle();
  assert.match(s.notices.at(-1), /offline/);
  assert.equal(s.cloud, "original");
  s.beforeMetadata = null;
  s.commands.sync();
  s.tick();
  s.commands.sync();
  assert.match(s.notices.at(-1), /正在同步/);
  await s.idle();
  assert.deepEqual(s.writes, ["PATCH"]);
  assert.equal(s.cloud, "pending");
});

for (const [method, initial] of [["POST", null], ["PATCH", "base"]]) {
  test(method + ": lost response after commit does not duplicate a write on retry", async () => {
    const s = setup("base", initial);
    if (initial) { await s.sync(); s.local = "new"; }
    const oldHash = s.pair.hash;
    s.afterCommit = () => { throw new Error("connection reset"); };
    await assert.rejects(s.sync(), /connection reset/);
    assert.equal(s.pair.hash, oldHash);
    s.afterCommit = null;
    await s.sync();
    assert.equal(s.local, s.cloud);
    assert.equal(s.saved.pairs[0].rev, s.rev);
    assert.deepEqual(s.writes, [method]);
  });
}

test("an offline edit after a lost response is preserved as a conflict", async () => {
  const s = setup("base", "base");
  await s.sync();
  s.local = "sent";
  s.afterCommit = () => { throw new Error("timeout"); };
  await assert.rejects(s.sync(), /timeout/);
  s.local = "offline edit";
  s.afterCommit = null;
  await s.sync();
  assert.equal(s.local, "offline edit");
  assert.equal(s.files.get(s.pair.conflict.path).content, "sent");
  assert.deepEqual(s.writes, ["PATCH"]);
});

test("multiple bindings: rate limit and conflict do not block other notes; unbound notes stay untouched", async () => {
  const s = setup("one", "one");
  const b = s.addNote("资料/二.md", "Doc2", "two", "two");
  const c = s.addNote("资料/三.md", "Doc3", "three", "three");
  const d = s.addNote("其他/四.md", "Doc4", "four", "four");
  const skip = s.addNote("其他/五.md", "Doc5", "private", null);
  for (const doc of [s, b, c, d]) await s.plugin.sync(doc.pair);
  s.plugin.state.auto = true;
  s.status = 429;
  s.local = "queued";
  b.local = "two-local";
  b.cloud = "two-remote";
  b.rev++;
  c.local = "three-local";
  d.cloud = "four-remote";
  d.rev++;
  s.tick();
  await s.idle();
  assert.match(s.notices[0], /429/);
  assert.equal(s.cloud, "one");
  assert.equal(s.files.get(b.pair.conflict.path).content, "two-remote");
  assert.equal(b.local, "two-local");
  assert.equal(c.cloud, "three-local");
  assert.equal(d.local, "four-remote");
  assert.equal(skip.calls, undefined);
  s.status = 0;
  s.tick();
  await s.idle();
  assert.equal(s.cloud, "queued");
  assert.deepEqual(c.writes, ["PATCH"]);
  s.events.rename({}, "资料");
  assert.deepEqual(Array.from(s.saved.pairs, p => p.id), ["Doc4"]);
});

test("a cloud document cannot be bound to two different files", async () => {
  const s = setup("A", "A");
  await s.sync();
  const other = s.addNote("另一篇.md", "Doc2", "B", null);
  await assert.rejects(s.plugin.sync({ ...other.pair, id: "Doc1" }), /已.*绑定/);
  assert.equal(s.saved.pairs.length, 1);
  assert.deepEqual(s.writes, []);
});

test("restarting keeps a conflict paused until matching content is confirmed manually", async () => {
  const s = setup("left", "right");
  s.plugin.state.auto = true;
  await s.sync();
  s.plugin.onunload();
  s.plugin = s.start();
  const count = s.calls;
  s.tick();
  await s.idle();
  assert.equal(s.calls, count);
  s.local = "right";
  s.commands.sync();
  await s.idle();
  assert.equal(s.saved.pairs[0].conflict, undefined);
  s.local = "resolved";
  s.tick();
  await s.idle();
  assert.equal(s.cloud, "resolved");
});

test("changing settings mid-upload cancels pending writes; clearing the secret disables requests", async () => {
  const s = setup("A", "A");
  await s.sync();
  s.tab.display();
  s.local = "B";
  s.beforeMetadata = () => s.setAppId("  changed  ");
  await assert.rejects(s.sync(), /设置已变化/);
  assert.equal(s.saved.appId, "changed");
  s.chooseSecret(null);
  const count = s.calls;
  await assert.rejects(s.sync(), /App Secret/);
  assert.equal(s.calls, count);
  assert.deepEqual(s.writes, []);
  s.buttons["解除绑定"]();
  assert.equal(s.saved.pairs.length, 0);
  assert.equal(s.cloud, "A");
});

test("disabling the plugin during a download prevents the local write", async () => {
  const s = setup("old", "old");
  await s.sync();
  s.cloud = "new";
  s.rev++;
  s.beforeMetadata = () => s.plugin.onunload();
  await assert.rejects(s.sync(), /已取消/);
  assert.equal(s.local, "old");
  assert.equal(s.saved.pairs[0].rev, 1);
});

test("concurrent metadata requests share application authentication", async () => {
  const s = setup("test");
  const api = s.plugin.client();
  await Promise.all([api.revision("Doc1"), api.revision("Doc1")]);
  assert.equal(s.authCalls, 1);
});

test("100000 UTF-16 units are lossless; over-limit, NUL and local clearing do not propagate", async () => {
  const s = setup("🚀".repeat(50000));
  await s.sync();
  assert.equal(s.cloud, s.local);
  const original = s.cloud;
  s.cloud += "字";
  s.rev++;
  await assert.rejects(s.sync(), /100000/);
  assert.equal(s.local, original);
  s.cloud = original;
  s.rev++;
  s.local = "a\0b";
  await assert.rejects(s.sync(), /空字符/);
  s.local = "";
  await assert.rejects(s.sync(), /清空/);
  assert.deepEqual(s.writes, ["POST"]);
});

test("a stale remote revision cannot roll local content back", async () => {
  const s = setup("current", "current");
  s.rev = 10;
  await s.sync();
  s.rev = 9;
  s.cloud = "obsolete";
  await assert.rejects(s.sync(), /版本/);
  assert.equal(s.local, "current");
  assert.equal(s.saved.pairs[0].rev, 10);
});

test("failed binding persistence never enables an unrecorded background upload", async () => {
  const s = setup("A", "A");
  s.plugin.state.auto = true;
  s.plugin.app.saveLocalStorage = () => { throw new Error("quota"); };
  await assert.rejects(s.sync(), /quota/);
  s.local = "not bound";
  s.tick();
  await s.idle();
  assert.deepEqual(s.writes, []);
  assert.equal(s.plugin.state.pairs.length, 0);
});

test("a recovered concurrent version can be merged in one confirmation without duplicate copies", async () => {
  const s = setup("base", "base");
  await s.sync();
  s.local = "local";
  s.prior = "intervening";
  await s.sync();
  const copy = s.pair.conflict.path;
  s.prior = null;
  s.local = "local + intervening";
  await s.sync();
  assert.equal(s.modal, "确认已合并冲突");
  s.buttons["提交合并结果"]();
  await s.idle();
  assert.equal(s.files.get(copy).content, "intervening");
  assert.equal(s.files.size, 2);
  assert.equal(s.pair.conflict, undefined);
  assert.equal(s.cloud, s.local);
});

test("cancel merge and preserve both snapshots when two conflicts use the same timestamp", async () => {
  const s = setup("local", "v1");
  s.now = 1700000000000;
  await s.sync();
  const first = s.pair.conflict.path;
  s.tab.display();
  await s.sync();
  s.buttons["取消"]();
  assert.equal(s.modal, "");
  assert.equal(s.pair.conflict.path, first);
  s.cloud = "v2";
  s.rev++;
  await s.sync();
  assert.notEqual(s.pair.conflict.path, first);
  assert.equal(s.files.get(first).content, "v1");
  assert.equal(s.files.get(s.pair.conflict.path).content, "v2");
  assert.equal(s.local, "local");
  assert.deepEqual(s.writes, []);
});

test("a missing local file detaches after restart, unrelated renames do nothing", async () => {
  const s = setup("base", "base");
  await s.sync();
  s.events.rename({}, "资料集");
  assert.equal(s.notices.length, 0);
  s.files.delete(s.pair.path);
  s.plugin = s.start();
  const count = s.calls;
  await s.plugin.run(s.plugin.state.pairs);
  assert.equal(s.calls, count);
  assert.equal(s.saved.pairs.length, 0);
  assert.equal(s.cloud, "base");
  s.commands.sync();
  assert.match(s.notices.at(-1), /请先绑定/);
  s.plugin.app.workspace.getActiveFile = () => null;
  s.commands.bind();
  assert.match(s.notices.at(-1), /请打开/);
});

test("stopping auto mid-batch skips all remaining documents", async () => {
  const s = setup("a", "a");
  const other = s.addNote("二.md", "Doc2", "b", "b");
  await s.sync();
  await s.plugin.sync(other.pair);
  const calls = other.calls;
  s.plugin.state.auto = true;
  s.beforeMetadata = () => { s.plugin.state.auto = false; };
  other.local = "not sent";
  s.tick();
  await s.idle();
  assert.equal(other.calls, calls);
  assert.equal(other.cloud, "b");
});

test("failed progress save keeps the previous baseline; the next sync reconciles without resending", async () => {
  const s = setup("base", "base");
  await s.sync();
  const save = s.plugin.app.saveLocalStorage;
  s.plugin.app.saveLocalStorage = () => { throw new Error("storage full"); };
  s.local = "pushed";
  await assert.rejects(s.sync(), /storage full/);
  assert.equal(s.cloud, "pushed");
  assert.equal(s.pair.rev, 1);
  assert.equal(s.saved.pairs[0].rev, 1);
  s.plugin.app.saveLocalStorage = save;
  await s.sync();
  assert.equal(s.pair.rev, s.rev);
  assert.equal(s.saved.pairs[0].rev, s.rev);
  assert.deepEqual(s.writes, ["PATCH"]);
});

test("100 alternating edits across ten restarts preserve Markdown and never resend on an idle tick", async () => {
  const s = setup("start", "start");
  s.plugin.state.auto = true;
  await s.sync();
  for (let i = 0; i < 100; i++) {
    if (i % 10 === 0) {
      s.plugin.onunload();
      s.plugin = s.start();
    }
    const text = `---\nstep: ${i}\n---\n# 要点 🚀\n[[源文|别名]]\n\n- [ ] x\t  \n\n`;
    if (i % 2) { s.cloud = text; s.rev++; }
    else s.local = text;
    s.tick();
    await s.idle();
    assert.equal(s.local, text);
    assert.equal(s.cloud, text);
    assert.equal(s.saved.pairs[0].rev, s.rev);
    const count = s.calls;
    s.tick();
    await s.idle();
    assert.equal(s.calls, count + 1);
  }
  assert.equal(s.files.size, 1);
  assert.equal(s.writes.length, 50);
  assert.deepEqual(s.notices, []);
});

test("48 virtual hours of minute polling, renewal, clock gaps and mixed changes", async () => {
  const s = setup("zero", "zero");
  s.now = 1800000000000;
  s.plugin.state.auto = true;
  await s.sync();
  for (let minute = 1; minute <= 2880; minute++) {
    s.now += 60000;
    if (minute % 120 === 0) { s.cloud = "cloud-" + minute; s.rev++; }
    else if (minute % 60 === 0) s.local = "local-" + minute;
    s.tick();
    await s.idle();
    assert.equal(s.local, s.cloud);
    assert.equal(s.saved.pairs[0].rev, s.rev);
  }
  assert.equal(s.authCalls, 33);
  assert.equal(s.writes.length, 24);
  assert.equal(s.files.size, 1);
  assert.deepEqual(s.notices, []);
});

test("100 notes with identical filenames across folders: mixed changes, conflicts, idle pass and detach", async () => {
  const s = setup("seed", "seed");
  const docs = Array.from({ length: 100 }, (_, i) =>
    s.addNote("folder" + i + "/index.md", "Page" + i, "n" + i, "n" + i));
  for (const doc of docs) await s.plugin.sync(doc.pair);
  s.plugin.state.auto = true;
  for (const [i, doc] of docs.entries()) {
    if (i % 4 & 1) doc.local += "L";
    if (i % 4 & 2) { doc.cloud += "R"; doc.rev++; }
  }
  s.tick();
  await s.idle();
  assert.equal(s.saved.pairs.length, 100);
  assert.equal(s.notices.length, 25);
  assert.equal(s.files.size, 126);
  const calls = docs.map(d => d.calls);
  s.tick();
  await s.idle();
  for (const [i, doc] of docs.entries()) {
    const conflict = i % 4 === 3;
    assert.equal(doc.writes.length, Number(i % 4 === 1));
    assert.equal(doc.calls - calls[i], conflict ? 0 : 1);
    assert.equal(doc.local, "n" + i + ["", "L", "R", "L"][i % 4]);
    assert.equal(doc.cloud, "n" + i + ["", "L", "R", "R"][i % 4]);
    if (conflict) assert.equal(s.files.get(doc.pair.conflict.path).content, doc.cloud);
  }
  s.events.rename({}, "folder1");
  assert.equal(s.saved.pairs.length, 99);
  assert.ok(s.saved.pairs.some(p => p.id === "Page10"));
  assert.equal(s.calls, undefined);
});

test("editing an open second view cancels upload even after the preflight checks", async () => {
  const s = setup("base", "base");
  await s.sync();
  s.local = "saved";
  const file = s.files.get(s.pair.path);
  const view = text => ({ view: { file, editor: { getValue: () => text } } });
  const views = [view("saved")];
  s.plugin.app.workspace.getLeavesOfType = () => views;
  let requests = 0;
  s.beforeMetadata = () => { if (++requests === 2) views.push(view("typing")); };
  await assert.rejects(s.sync(), /未保存/);
  assert.equal(s.cloud, "base");
  assert.deepEqual(s.writes, []);
});

test("a competing local writer during vault.process must not turn a failed pull into an automatic push", async () => {
  const s = setup("base", "base");
  await s.sync();
  s.plugin.state.auto = true;
  s.cloud = "important remote changes";
  s.rev++;
  const vault = s.plugin.app.vault;
  const original = vault.process;
  vault.process = async (...args) => {
    await original(...args);
    s.local = "other plugin restored a different snapshot";
  };
  s.tick();
  await s.idle();
  vault.process = original;
  s.tick();
  await s.idle();
  assert.equal(s.cloud, "important remote changes");
  assert.equal(s.local, "other plugin restored a different snapshot");
  assert.equal(s.files.get(s.pair.conflict.path).content, s.cloud);
  assert.deepEqual(s.writes, []);
});

test("failed saving the auto setting cannot silently turn background uploads on", async () => {
  const s = setup("base", "base");
  await s.sync();
  s.tab.display();
  s.plugin.app.saveLocalStorage = () => { throw new Error("quota"); };
  assert.doesNotThrow(() => s.toggle(true));
  s.local = "unsent";
  s.tick();
  await s.idle();
  assert.equal(s.cloud, "base");
  assert.equal(s.plugin.state.auto, false);
  assert.equal(s.saved.auto, false);
  assert.ok(s.notices.length);
});

test("a clock rollback cannot stall the entire queue for hours", async () => {
  const s = setup("base", "base");
  s.now = 1800000000000;
  await s.sync();
  s.now -= 3 * 3600000;
  s.wait = 0;
  await s.plugin.client().revision(s.pair.id);
  assert.ok(s.wait <= 350, "unbounded delay: " + s.wait);
});

test("interrupted local write neither advances the checkpoint nor publishes partial text", async () => {
  const s = setup("before", "before");
  await s.sync();
  s.cloud = "after"; s.rev++;
  const vault = s.plugin.app.vault;
  const original = vault.process;
  vault.process = async () => { s.local = "partial"; throw new Error("disk full"); };
  await assert.rejects(s.sync(), /disk full/);
  assert.equal(s.saved.pairs[0].rev, 1);
  vault.process = original;
  s.plugin.onunload();
  s.plugin = s.start();
  s.commands.sync();
  await s.idle();
  assert.equal(s.local, "partial");
  assert.equal(s.cloud, "after");
  assert.equal(s.files.get(s.saved.pairs[0].conflict.path).content, s.cloud);
  assert.deepEqual(s.writes, []);
});

test("a failed conflict copy never advances the baseline; next run recreates it", async () => {
  const s = setup("same", "same");
  await s.sync();
  const vault = s.plugin.app.vault;
  const original = vault.create;
  vault.create = async () => { throw new Error("disk full"); };
  s.cloud = "remote"; s.rev++;
  s.local = "mine";
  await assert.rejects(s.sync(), /disk full/);
  assert.equal(s.saved.pairs[0].rev, 1);
  vault.create = original;
  await s.sync();
  assert.equal(s.files.get(s.pair.conflict.path).content, "remote");
  assert.equal(s.local, "mine");
  assert.deepEqual(s.writes, []);
});

test("a replaced local file object at the same path aborts a pending upload", async () => {
  const s = setup("same", "same");
  await s.sync();
  s.local = "pending";
  s.beforeMetadata = () => s.files.set(s.pair.path, { ...s.files.get(s.pair.path) });
  await assert.rejects(s.sync(), /已取消/);
  assert.equal(s.cloud, "same");
  assert.deepEqual(s.writes, []);
});

test("after restart, a duplicate binding cannot propagate one note into two cloud documents", async () => {
  const s = setup("A", "A");
  const b = s.addNote("B.md","Doc2","B","B");
  await s.sync();
  await s.plugin.sync(b.pair);
  s.saved.pairs[1].path = s.pair.path;
  s.saved.auto = true;
  s.plugin.onunload();
  s.plugin = s.start();
  s.local = "edited";
  s.tick();
  await s.idle();
  assert.equal(b.cloud, "B");
  assert.equal(s.plugin.state.auto, false);
  assert.ok(s.notices.length);
});

test("invalid automatic setting must never be treated as enabled on restart", async () => {
  const s = setup("untouched","untouched");
  await s.sync();
  s.saved.auto = "false";
  s.plugin.onunload();
  s.plugin = s.start();
  s.local = "new";
  s.tick();
  await s.idle();
  assert.deepEqual(s.writes, []);
  assert.equal(s.plugin.state.auto, false);
});

test("sleep past expiry and failed renewal: checkpoint retained and next attempt succeeds", async () => {
  const s = setup("night", "night");
  s.now = 1800000000000;
  await s.sync();
  s.now += 12 * 3600000;
  s.authUnavailable = true;
  s.local = "morning";
  await assert.rejects(s.sync(), /503/);
  assert.equal(s.cloud, "night");
  assert.equal(s.saved.pairs[0].rev, 1);
  s.authUnavailable = false;
  await s.sync();
  assert.equal(s.authCalls, 3);
  assert.equal(s.cloud, "morning");
  assert.deepEqual(s.writes, ["PATCH"]);
});

for (const [name, mutate] of [
  ["missing root", items => items.shift()],
  ["wrong language", items => items[2].code.style.language = 1],
  ["nested code block", items => items[2].parent_id = "Child"],
  ["extra code block", items => items.push({ ...items[2], block_id: "Other" })],
  ["non-text content", items => items[2].code.elements.push({ equation: {} })],
  ["incomplete content", items => delete items[2].code.elements]
]) {
  test("refuse unsupported document: " + name, async () => {
    const s = setup("base", "base");
    await s.sync();
    s.local = "draft";
    s.changeBlocks = mutate;
    await assert.rejects(s.sync(), /根块|Markdown|非文本元素|不完整/);
    assert.equal(s.local, "draft");
    assert.equal(s.cloud, "base");
    assert.deepEqual(s.writes, []);
    assert.equal(s.saved.pairs[0].rev, 1);
  });
}

test("damaged binding data stops startup without dropping the stored records", async () => {
  const s = setup("base","base");
  await s.sync();
  s.plugin.onunload();
  const pair = s.saved.pairs[0];
  for (const pairs of [null, [null], [{ ...pair, block: "" }], [{ ...pair, rev: -1 }],
    [pair, { ...pair, path: "other.md" }]]) {
    s.saved = { ...s.saved, auto: true, pairs };
    const before = structuredClone(s.saved);
    const instance = s.start();
    assert.equal(instance.state.auto, false);
    assert.equal(instance.state.pairs.length, 0);
    assert.deepEqual(s.saved, before);
    assert.match(s.notices.at(-1), /已停止同步/);
  }
});

test("the same plugin instance can be unloaded and initialized again", async () => {
  const s = setup("before","before");
  s.plugin.state.auto = true;
  await s.sync();
  s.plugin.onunload();
  s.cloud = "after";
  s.rev++;
  s.tick();
  await s.idle();
  assert.equal(s.local, "before");
  s.plugin.onload();
  s.tick();
  await s.idle();
  assert.equal(s.local, "after");
  assert.equal(s.saved.pairs[0].rev, s.rev);
  assert.deepEqual(s.writes, []);
});

test("status button binds, syncs and reports direction, pending changes, errors and conflicts", async () => {
  const s = setup("one");
  const { button } = s;
  assert.equal(button.icon, "unlink-2");
  assert.match(button["aria-label"], /绑定当前笔记/);
  button.onclick();
  assert.equal(s.modalTitle.icon, "link-2");
  s.input("https://example.feishu.cn/docx/Doc1");
  s.buttons["绑定并同步"]();
  assert.equal(button.disabled, true);
  assert.equal(button.icon, "refresh-cw");
  await s.idle();
  assert.equal(button.disabled, false);
  assert.equal(button.icon, "circle-check");
  assert.equal(s.notice.icon, "cloud-upload");
  const file = s.files.get(s.pair.path);
  s.events["editor-change"](null, { file });
  assert.equal(button.dataset.state, "pending");
  s.deny = true;
  button.onclick();
  await s.idle();
  assert.equal(button.dataset.state, "error");
  assert.equal(s.notice.icon, "circle-alert");
  s.deny = false;
  s.cloud = "remote"; s.rev++;
  s.beforeProcess = () => s.events.modify(file);
  button.onclick();
  await s.idle();
  assert.equal(button.dataset.state, "synced");
  assert.equal(s.notice.icon, "cloud-download");
  s.local = "left"; s.cloud = "right"; s.rev++;
  button.onclick();
  await s.idle();
  assert.equal(button.dataset.state, "conflict");
  s.events.modify(file);
  assert.equal(button.icon, "git-merge");
  button.onclick();
  await s.idle();
  assert.equal(s.modalTitle.icon, "git-merge");
  s.plugin.detach(s.pair.path);
  assert.equal(button.dataset.state, "unbound");
  assert.equal(s.notice.icon, "unlink");
});

test("status follows the active file without reads or uploads and has a text fallback", async () => {
  const s = setup("A", "A");
  await s.sync();
  const ws = s.plugin.app.workspace;
  const current = ws.getActiveFile;
  s.events["file-open"]();
  assert.equal(s.button.dataset.state, "linked");
  const count = s.calls;
  const other = s.addNote("other.md", "Doc2", "B", null);
  ws.getActiveFile = () => s.files.get(other.pair.path);
  s.events["active-leaf-change"]();
  s.events.modify(s.files.get(s.pair.path));
  assert.equal(s.button.dataset.state, "unbound");
  ws.getActiveFile = () => null;
  s.events["file-open"]();
  assert.equal(s.visible, false);
  ws.getActiveFile = current;
  s.missingIcon = "file-pen-line";
  s.events["file-open"]();
  assert.equal(s.visible, true);
  assert.equal(s.button.icon, null);
  assert.match(s.button.text, /待同步/);
  assert.equal(s.calls, count);
  assert.equal(other.calls, undefined);
});

test("editing during a push leaves the status pending for the next pass", async () => {
  const s = setup("A", "A");
  await s.sync();
  s.local = "push";
  s.afterCommit = () => {
    s.local = "new draft";
    s.events.modify(s.files.get(s.pair.path));
  };
  s.button.onclick();
  await s.idle();
  assert.equal(s.cloud, "push");
  assert.equal(s.button.dataset.state, "pending");
});
