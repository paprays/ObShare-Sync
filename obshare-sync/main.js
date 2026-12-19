"use strict";
// 同步专用版，应用认证和文档块请求改自 xigua222/ObShare 1.2.1 的 feishu-api.ts。
const { Plugin, PluginSettingTab, Modal, Notice, SecretComponent, Setting, getIcon, requestUrl } = require("obsidian");

const API = "https://open.feishu.cn/open-apis";
const ID = /^[a-zA-Z0-9_-]+$/;
const KEY = "obshare-sync:v1";
const STATUS = {
  unbound: ["unlink-2", "未绑定"],
  linked: ["link-2", "已绑定"],
  pending: ["file-pen-line", "待同步"],
  syncing: ["refresh-cw", "同步中"],
  synced: ["circle-check", "已同步"],
  conflict: ["git-merge", "冲突暂停"],
  error: ["circle-alert", "同步失败"]
};

function prependIcon(el, name) {
  if (!el) return;
  const icon = getIcon(name);
  if (!icon) return;
  icon.classList.add("obshare-sync-icon");
  icon.setAttribute("aria-hidden", "true");
  el.prepend(icon);
}

function notice(message, icon = "info") {
  const n = new Notice(`ObShare Sync：${message}`, 8000);
  prependIcon(n.messageEl, icon);
}

function setting(parent, label, icon) {
  const row = new Setting(parent).setName(label);
  prependIcon(row.nameEl, icon);
  return row;
}

function action(button, label, icon) {
  button.setButtonText(label);
  prependIcon(button.buttonEl, icon);
  return button;
}

function check(ok, message) {
  if (!ok) throw new Error(message);
}

function documentId(url) {
  const match = /^https:\/\/(?:[a-z0-9-]+\.)*feishu\.cn\/docx\/([a-zA-Z0-9_-]+)\/?(?:[?#].*)?$/i.exec(url.trim());
  check(match, "请粘贴飞书 /docx/ 链接，不支持知识库或旧版文档链接。");
  return match[1];
}

function markdown(text) {
  const value = text.replace(/\r\n/g, "\n");
  check(value.length <= 100000 && !value.includes("\0"), "单个代码块最多 100000 个 UTF-16 单元，且不能包含空字符。");
  return value;
}

async function digest(text) {
  const hash = await crypto.subtle.digest("SHA-256", new TextEncoder().encode(text));
  return Array.from(new Uint8Array(hash), b => b.toString(16).padStart(2, "0")).join("");
}

function readBlock(data, id) {
  check(data.has_more === false && Array.isArray(data.items), "文档过大或响应不完整，请使用单独的空白文档。");
  const root = data.items.find(b => b.block_type === 1 && b.block_id === id);
  check(root, "找不到飞书文档根块。");
  let block = null;
  for (const b of data.items) {
    if (b === root) continue;
    if (b.block_type === 2 && b.text?.elements?.every(e => e.text_run?.content === "")) continue;
    check(!block && b.block_type === 14 && b.code?.style?.language === 39 && b.parent_id === id,
      "请使用空白文档或仅含一个 Markdown 代码块的文档，不能混入其他正文。");
    check(b.block_id && ID.test(b.block_id) && Array.isArray(b.code.elements), "飞书代码块不完整。");
    block = b;
  }
  if (!block) return { block: null, text: "" };
  const text = block.code.elements.map(e => {
    check(typeof e.text_run?.content === "string", "代码块中有非文本元素，已停止同步。");
    return e.text_run.content;
  }).join("");
  return { block: block.block_id, text: markdown(text) };
}

async function call(path, method, body, token) {
  const headers = { "Content-Type": "application/json; charset=utf-8" };
  if (token) headers.Authorization = `Bearer ${token}`;
  const response = await requestUrl({ url: API + path, method, headers, body: JSON.stringify(body), throw: false });
  check(response.status >= 200 && response.status < 300, `飞书 HTTP ${response.status}，请检查网络、授权和文档权限。`);
  const result = response.json;
  check(result.code === 0, `飞书请求失败（${result.code}），请检查应用和文档权限。`);
  return result;
}

class FeishuApiClient {
  constructor(appId, secret) {
    this.appId = appId;
    this.secret = secret;
    this.nextRequest = 0;
  }
  async getAccessToken() {
    const now = Date.now();
    if (this.accessToken && now < this.tokenExpireTime - 30 * 60 * 1e3) {
      return this.accessToken;
    }
    if (this.tokenRefreshPromise) {
      return await this.tokenRefreshPromise;
    }
    this.tokenRefreshPromise = this.performTokenRefresh();
    try {
      const token = await this.tokenRefreshPromise;
      return token;
    } finally {
      this.tokenRefreshPromise = null;
    }
  }

  async performTokenRefresh() {
    const result = await call("/auth/v3/tenant_access_token/internal", "POST", {
      app_id: this.appId, app_secret: this.secret
    });
    check(result.tenant_access_token, "飞书应用认证失败。");
    this.accessToken = result.tenant_access_token;
    this.tokenExpireTime = Date.now() + result.expire * 1000;
    return this.accessToken;
  }

  async request(id, suffix = "", method = "GET", body, beforeWrite) {
    check(typeof id === "string" && ID.test(id), "文档 ID 无效。");
    const token = await this.getAccessToken();
    const wait = Math.min(350, this.nextRequest - Date.now());
    if (wait > 0) await new Promise(resolve => setTimeout(resolve, wait));
    if (beforeWrite) await beforeWrite();
    this.nextRequest = Date.now() + 350;
    const result = await call(`/docx/v1/documents/${id}${suffix}`, method, body, token);
    check(result.data, "飞书未返回文档数据。");
    return result.data;
  }

  async revision(id) {
    const { document } = await this.request(id);
    check(document?.document_id === id && Number.isSafeInteger(document.revision_id) && document.revision_id > 0,
      "无法确认飞书文档版本。");
    return document.revision_id;
  }

  async read(id, rev) {
    const data = await this.request(id, `/blocks?page_size=500&document_revision_id=${rev}`);
    return { rev, ...readBlock(data, id) };
  }

  async write(id, remote, text, beforeWrite) {
    check(await this.revision(id) === remote.rev, "飞书文档刚被修改，本次未写入，请重新同步。");
    const query = `?document_revision_id=${remote.rev}&client_token=${crypto.randomUUID()}`;
    const elements = [{ text_run: { content: text } }];
    const result = remote.block
      ? await this.request(id, "/blocks/batch_update" + query, "PATCH", {
          requests: [{ block_id: remote.block, update_text_elements: { elements } }]
        }, beforeWrite)
      : await this.request(id, `/blocks/${id}/children${query}`, "POST", {
          index: -1, children: [{ block_type: 14, code: { style: { language: 39 }, elements } }]
        }, beforeWrite);
    const committed = result.document_revision_id;
    check(Number.isSafeInteger(committed) && committed > remote.rev, "飞书未返回新版本，请核对文档历史。");
    // 飞书可接收基于旧版本的编辑，版本跳号时保留提交前的云端正文。
    if (committed > remote.rev + 1) {
      const prior = await this.read(id, committed - 1);
      if (prior.text !== remote.text && prior.text !== text) return { ...prior, rev: committed, concurrent: true };
    }
    const current = await this.read(id, await this.revision(id));
    check(current.rev === result.document_revision_id && current.text === text && current.block &&
      (!remote.block || current.block === remote.block), "飞书回读与提交内容不一致，请检查文档及版本历史，未推进同步记录。");
    return current;
  }
}

class ObShareSync extends Plugin {
  onload() {
    this.stopped = false;
    this.state = { appId: "", secretName: "", auto: false, pairs: [] };
    const saved = this.app.loadLocalStorage(KEY);
    if (saved != null) {
      const pairs = saved.pairs;
      if (!Array.isArray(pairs) || pairs.some(p => typeof p?.path !== "string" || !p.path.endsWith(".md") ||
          typeof p.id !== "string" || !ID.test(p.id) || typeof p.block !== "string" || !ID.test(p.block) ||
          !Number.isSafeInteger(p.rev) || p.rev <= 0 || !(p.hash || p.conflict)) ||
          new Set(pairs.map(p => p.path)).size !== pairs.length || new Set(pairs.map(p => p.id)).size !== pairs.length) {
        notice("本地绑定有重复或缺失，已停止同步。请检查绑定记录后重新加载插件。", "circle-alert");
        return;
      }
      this.state = { ...saved, auto: saved.auto === true };
    }
    this.addSettingTab(new SyncSettings(this.app, this));
    const bind = () => {
      const file = this.app.workspace.getActiveFile();
      if (file?.extension !== "md") return notice("请打开 Markdown 笔记。");
      new BindModal(this, file).open();
    };
    const sync = () => {
      const pair = this.activePair();
      if (!pair) return notice("请先绑定当前笔记。", STATUS.unbound[0]);
      void this.run([pair]);
    };
    this.addCommand({ id: "bind", icon: "link-2", name: "绑定当前笔记到飞书文档", callback: bind });
    this.addCommand({ id: "sync", icon: "refresh-cw", name: "立即双向同步当前笔记", callback: sync });

    this.feedback = new WeakMap();
    const bar = this.addStatusBarItem?.();
    if (bar) {
      this.status = bar.createEl("button", { cls: "clickable-icon obshare-sync-status" });
      this.status.onclick = () => this.activePair() ? sync() : bind();
      const refresh = () => this.renderStatus();
      this.registerEvent(this.app.workspace.on("file-open", refresh));
      this.registerEvent(this.app.workspace.on("active-leaf-change", refresh));
      const markEdited = file => {
        if (file?.extension !== "md") return;
        const pair = this.syncing?.path === file.path ? this.syncing : this.state.pairs.find(p => p.path === file.path);
        if (!pair || this.feedback.get(pair) === "pending") return;
        this.feedback.set(pair, "pending");
        refresh();
      };
      this.registerEvent(this.app.vault.on("modify", markEdited));
      this.registerEvent(this.app.workspace.on("editor-change", (_, info) => markEdited(info.file)));
      refresh();
    }
    this.registerEvent(this.app.vault.on("delete", file => this.detach(file.path)));
    this.registerEvent(this.app.vault.on("rename", (_, oldPath) => this.detach(oldPath)));
    this.app.workspace.onLayoutReady(() => {
      this.renderStatus();
      if (!this.stopped) this.registerInterval(window.setInterval(() => {
        if (this.state.auto) void this.run(this.state.pairs.filter(p => !p.conflict), true);
      }, 60000));
    });
  }

  onunload() { this.stopped = true; }

  activePair() {
    const file = this.app.workspace.getActiveFile();
    return this.state.pairs.find(p => p.path === file?.path);
  }

  renderStatus() {
    const button = this.status;
    if (!button || this.stopped) return;
    const file = this.app.workspace.getActiveFile();
    button.parentElement.toggle(file?.extension === "md");
    if (file?.extension !== "md") return;
    const pair = this.activePair();
    let state = pair ? this.feedback.get(pair) || "linked" : "unbound";
    if (pair?.conflict) state = "conflict";
    if (this.syncing?.path === file.path) state = "syncing";
    if (button.dataset.state === state) return;
    const [icon, label] = STATUS[state];
    button.dataset.state = state;
    button.disabled = state === "syncing";
    button.setText(`飞书 · ${label}`);
    prependIcon(button, icon);
    const hint = !pair ? "绑定当前笔记到飞书文档" : pair.conflict ? "检查冲突并确认合并" : "立即双向同步当前笔记";
    button.setAttribute("aria-label", button.disabled ? "飞书正在同步" : `飞书 · ${label}，${hint}`);
  }

  save(pairs = this.state.pairs) { this.app.saveLocalStorage(KEY, { ...this.state, pairs }); }

  detach(path) {
    const keep = this.state.pairs.filter(p => p.path !== path && !p.path.startsWith(path + "/"));
    if (keep.length === this.state.pairs.length) return;
    this.state.pairs = keep;
    this.renderStatus();
    this.save();
    notice(`已解除绑定：${path}。两端文件都保留。`, "unlink");
  }

  client() {
    const { appId, secretName } = this.state;
    const secret = secretName && this.app.secretStorage.getSecret(secretName);
    check(appId && secret, "请在 ObShare Sync 设置中填写 App ID 并选择 App Secret。");
    if (!this.api || this.api.appId !== appId || this.api.secret !== secret) {
      this.api = new FeishuApiClient(appId, secret);
    }
    return this.api;
  }

  async run(pairs, automatic = false, resolution = null) {
    if (this.busy) return automatic ? undefined : notice("正在同步，请稍后重试。", "refresh-cw");
    this.busy = true;
    try {
      for (const pair of pairs) {
        if (this.stopped || (automatic && !this.state.auto)) break;
        this.syncing = pair;
        this.feedback.delete(pair);
        this.renderStatus();
        try {
          const result = await this.sync(pair, automatic, resolution);
          if (result?.pulled || !this.feedback.has(pair)) this.feedback.set(pair, "synced");
          if (result && (!automatic || pair.conflict)) notice(`${pair.path}：${result.text}`, result.icon);
        } catch (err) {
          this.feedback.set(pair, "error");
          notice(`${pair.path}：${err.message}`, "circle-alert");
        } finally {
          this.syncing = null;
          this.renderStatus();
        }
      }
    } finally { this.busy = false; }
  }

  async sync(pair, automatic, resolution) {
    const { vault, workspace } = this.app;
    const { path, id } = pair;
    const binding = !pair.hash && !pair.conflict;
    const file = vault.getFileByPath(path);
    if (!file && !binding) this.detach(path);
    check(file?.extension === "md", "笔记不存在，未同步。");
    const api = this.client();
    const valid = () => {
      check(!this.stopped && (!automatic || this.state.auto) && this.api === api && file.path === path && vault.getFileByPath(path) === file,
        "同步已取消，文件或设置已变化。");
      if (binding) check(!this.state.pairs.some(p => p.id === id || p.path === path), "笔记或文档已经绑定。");
      else check(this.state.pairs.includes(pair), "已解除绑定。");
    };
    valid();
    const raw = await vault.read(file);
    const local = markdown(raw);
    const verify = text => {
      valid();
      check(text === raw, "本地内容刚被修改，已取消本次写入。");
      for (const { view } of workspace.getLeavesOfType("markdown")) {
        if (view.file === file && view.editor) check(markdown(view.editor.getValue()) === local, "编辑器有未保存的修改，请稍后重试。");
      }
    };
    const verifyLocal = async () => verify(await vault.read(file));
    const localHash = await digest(local);
    const rev = await api.revision(id);
    check(!pair.rev || rev >= pair.rev, "飞书返回了旧版本，已取消同步，请稍后重试。");
    if (automatic && rev === pair.rev && localHash === pair.hash) return;
    const remote = await api.read(id, rev);
    check(!pair.block || pair.block === remote.block, "原代码块已删除或被替换，请核对后重新绑定。");
    check(local || remote.text, "两端都为空，请在任一端输入内容后绑定。");
    const remoteHash = await digest(remote.text);
    await verifyLocal();
    let hash = localHash;
    let target = remote;
    let conflict = false;
    let result = { text: "两端一致。", icon: "circle-check" };
    if (local !== remote.text) {
      check(binding || (local.trim() && remote.text.trim()), "一端内容已清空，不会自动清空另一端。请手动核对。");
      const merged = resolution && resolution.local === localHash && resolution.remote === remoteHash && pair.conflict?.hash === remoteHash;
      if (resolution) check(merged, "确认期间内容发生变化，请重新同步。");
      if (merged || (binding ? !remote.text : !pair.conflict && pair.hash === remoteHash)) {
        check(local.trim(), "不能上传空白内容。");
        target = await api.write(id, remote, local, verifyLocal);
        conflict = !!target.concurrent;
        result = { text: "已更新飞书代码块。", icon: "cloud-upload" };
      } else if (binding ? !local : !pair.conflict && pair.hash === localHash) {
        check(remote.text.trim(), "不能下载空白内容。");
        check(await api.revision(id) === remote.rev, "飞书内容刚被修改，请重新同步。");
        await vault.process(file, current => {
          verify(current);
          return raw.includes("\r\n") ? remote.text.replace(/\n/g, "\r\n") : remote.text;
        });
        check(markdown(await vault.read(file)) === remote.text, "回写时本地内容发生变化，未更新同步记录。请检查两端内容。");
        hash = remoteHash;
        result = { text: "已更新本地笔记。", icon: "cloud-download", pulled: true };
      } else {
        if (pair.conflict?.hash === remoteHash && vault.getFileByPath(pair.conflict.path)) {
          new MergeModal(this, pair, { local: localHash, remote: remoteHash }).open();
          return;
        }
        conflict = true;
      }
    }
    valid();
    const next = { ...pair, block: target.block, rev: target.rev, conflict: undefined };
    if (conflict) {
      const name = `${path.slice(0, -3)}.feishu-conflict-${Date.now()}`;
      const copy = vault.getFileByPath(name + ".md") ? `${name}-${crypto.randomUUID()}.md` : name + ".md";
      await vault.create(copy, target.text);
      valid();
      // 并发提交后，副本保留旧内容，合并确认需要核对刚提交的内容。
      next.conflict = { path: copy, hash: target.concurrent ? localHash : remoteHash };
      result = { text: `检测到并发修改，已暂停。飞书副本：${copy}。合并到原笔记后手动同步。`, icon: "git-merge" };
    } else {
      if (pair.hash === hash && pair.rev === target.rev && !pair.conflict) return result;
      next.hash = hash;
    }
    // 保存成功后才允许后台任务使用新绑定和同步记录。
    const pairs = this.state.pairs;
    this.save(binding ? [...pairs, next] : pairs.map(p => p === pair ? next : p));
    Object.assign(pair, next);
    if (binding) pairs.push(pair);
    return result;
  }
}

class BindModal extends Modal {
  constructor(plugin, file) {
    super(plugin.app);
    this.setTitle("绑定飞书文档");
    prependIcon(this.titleEl, "link-2");
    const path = file.path;
    this.contentEl.createEl("p", { text: `${path} ↔ 指定文档中的 Markdown 代码块。空白端将接收另一端全文（含 YAML）；两端都有不同内容时保留两份。` });
    this.contentEl.createEl("p", { text: "仅绑定可信的私有文档。所有有权查看文档的人都能读到源文；编辑者的修改会写回本地。插件不更改权限，不上传附件或关联笔记。" });
    let url = "";
    setting(this.contentEl, "飞书文档链接", "file-text").addText(t => t.setPlaceholder("https://…feishu.cn/docx/…").onChange(v => url = v));
    new Setting(this.contentEl).addButton(b => action(b, "绑定并同步", "refresh-cw").setCta().onClick(() => {
      try {
        const id = documentId(url);
        check(file.path === path && plugin.app.vault.getFileByPath(path) === file, "笔记已变化，请重新打开绑定窗口。");
        this.close();
        void plugin.run([{ path, id }]);
      } catch (err) { notice(err.message, "circle-alert"); }
    }));
  }
}

class MergeModal extends Modal {
  constructor(plugin, pair, resolution) {
    super(plugin.app);
    this.setTitle("确认已合并冲突");
    prependIcon(this.titleEl, "git-merge");
    this.contentEl.createEl("p", { text: `飞书副本：${pair.conflict.path}。请确认已将需要保留的内容合并到 ${pair.path}。继续会用这篇笔记替换飞书代码块，并恢复同步。` });
    new Setting(this.contentEl).addButton(b => b.setButtonText("取消").onClick(() => this.close()))
      .addButton(b => action(b, "提交合并结果", "check").setWarning().onClick(() => {
        this.close();
        void plugin.run([pair], false, resolution);
      }));
  }
}

class SyncSettings extends PluginSettingTab {
  constructor(app, plugin) {
    super(app, plugin);
    this.plugin = plugin;
  }
  display() {
    const { containerEl: el, plugin } = this;
    const state = plugin.state;
    el.empty();
    const change = (key, value) => {
      try {
        this.app.saveLocalStorage(KEY, { ...state, [key]: value });
        state[key] = value;
      } catch {
        state.auto = false;
        notice("设置保存失败，本次已停用自动同步。请检查本地存储，重启前确认设置已保存。", "circle-alert");
        this.display();
      }
      if (key !== "auto") plugin.api = null;
    };
    setting(el, "飞书应用 App ID", "app-window").addText(t => t.setValue(state.appId).onChange(v => change("appId", v.trim())));
    const secret = setting(el, "App Secret", "key-round").setDesc("在 Obsidian 密钥库中选择飞书自建应用密钥。请授予应用目标文档的读写权限。");
    new SecretComponent(this.app, secret.controlEl).setValue(state.secretName).onChange(v => change("secretName", v || ""));
    setting(el, "自动双向同步", "refresh-cw").setDesc("每 60 秒检查已绑定的笔记。包含 YAML 源文，不同步附件或删除。发生冲突时暂停该篇。")
      .addToggle(t => t.setValue(state.auto).onChange(v => change("auto", v)));
    for (const pair of state.pairs) {
      setting(el, pair.path, pair.conflict ? "git-merge" : "file-text")
        .setDesc(pair.conflict ? `冲突暂停：${pair.conflict.path}` : `飞书文档：${pair.id}`)
        .addButton(b => action(b, "解除绑定", "unlink").onClick(() => { plugin.detach(pair.path); this.display(); }));
    }
  }
}

module.exports = ObShareSync;
