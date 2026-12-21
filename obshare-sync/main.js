"use strict";
// 应用认证和文档块请求改自 xigua222/ObShare 1.2.1 的 feishu-api.ts。
const { Plugin, PluginSettingTab, Modal, Notice, SecretComponent, Setting, getIcon, getAllTags, requestUrl } = require("obsidian");

const API = "https://open.feishu.cn/open-apis";
const ID = /^[a-zA-Z0-9_-]+$/;
const KEY = "obshare-sync:v1";
const STATUS = {
  unbound: ["unlink-2", "未绑定"],
  shared: ["cloud", "已分享"],
  changed: ["file-pen-line", "分享后有修改"],
  offline: ["cloud-off", "等待重试"],
  excluded: ["shield", "已排除"],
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

function folderId(input) {
  const value = input.trim();
  return ID.test(value) ? value :
    /^https:\/\/(?:[a-z0-9-]+\.)*feishu\.cn\/drive\/folder\/([\w-]+)\/?(?:[?#].*)?$/i.exec(value)?.[1] || "";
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

async function call(path, method, body, token, contentType) {
  const headers = { "Content-Type": contentType || "application/json; charset=utf-8" };
  if (token) headers.Authorization = `Bearer ${token}`;
  const response = await requestUrl({ url: API + path, method, headers, body: contentType ? body : JSON.stringify(body), throw: false });
  const reason = { 401:"应用认证失效，请检查凭证后重试。", 403:"没有访问权限，请将应用添加为文档协作者。", 404:"找不到文档，请核对链接和访问权限。", 429:"请求频繁，请稍后重试。" };
  check(response.status >= 200 && response.status < 300, "飞书 HTTP " + response.status + "：" + (reason[response.status] || "请检查网络和应用权限。"));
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

  async uploadFile(name, bytes, parent, docId) {
    check(name && !/[\0\r\n"]/.test(name) && typeof parent==="string" && ID.test(parent) && (docId===undefined || typeof docId==="string" && ID.test(docId)), "文件名或上传位置无效。");
    check(bytes.byteLength > 0 && bytes.byteLength <= 20*1024*1024, "单个上传文件不能为空或超过 20 MiB。");
    const form = new FormData();
    form.append("file_name", name);
    form.append("parent_type", docId ? "docx_image" : "explorer");
    form.append("parent_node", parent);
    form.append("size", String(bytes.byteLength));
    if (docId) form.append("extra", JSON.stringify({drive_route_token:docId}));
    form.append("file", new Blob([bytes], {type:"application/octet-stream"}), name);
    const body = new Response(form);
    const path = docId ? "/drive/v1/medias/upload_all" : "/drive/v1/files/upload_all";
    const result = await call(path,"POST",await body.arrayBuffer(),await this.getAccessToken(),body.headers.get("content-type"));
    const token = result.data?.file_token;
    check(typeof token === "string" && ID.test(token), "飞书未返回有效的上传标识。");
    return token;
  }

  async importMarkdown(name, fileToken, folder) {
    const path = "/drive/v1/import_tasks";
    const task = await call(path,"POST",{
      file_extension:"md",file_name:titleOf(name),file_token:fileToken,type:"docx",
      point:{mount_type:1,mount_key:folder}
    },await this.getAccessToken());
    const ticket = task.data?.ticket;
    check(typeof ticket === "string" && ID.test(ticket), "飞书未返回有效的导入任务。");
    for (let i=0; i<20; i++) {
      await new Promise(resolve=>setTimeout(resolve,1500));
      const {data} = await call(path+"/"+ticket,"GET",undefined,await this.getAccessToken());
      const result = data?.result ?? data;
      if (result?.job_status === 0) return result;
      check([1,2].includes(result?.job_status), "飞书导入失败，请检查文件格式、大小和文件夹权限。");
    }
    throw new Error("飞书导入超时，请到目标文件夹核对后再试。");
  }

  async imageBlocks(id) {
    const blocks = [], seen = new Set();
    let page = "";
    do {
      check(!seen.has(page), "飞书返回了重复的分页标识。");
      seen.add(page);
      const data = await this.request(id, "/blocks?page_size=500&document_revision_id=-1" +
        (page ? "&page_token="+encodeURIComponent(page) : ""));
      check(Array.isArray(data.items) && typeof data.has_more === "boolean" &&
        (!data.has_more || typeof data.page_token==="string" && data.page_token), "飞书返回的图片列表不完整。");
      blocks.push(...data.items.filter(b=>b.block_type===27));
      page = data.has_more ? data.page_token : "";
    } while (page);
    return blocks;
  }

  async replaceImage(id, block, file, bytes, validate) {
    check(typeof block==="string" && ID.test(block), "飞书图片位置无效。");
    const bitmap = await createImageBitmap(new Blob([bytes]));
    const scale = Math.min(1,1200/bitmap.width,800/bitmap.height);
    const width = Math.max(1,Math.round(bitmap.width*scale)), height = Math.max(1,Math.round(bitmap.height*scale));
    bitmap.close();
    validate();
    const token = await this.uploadFile(file.name,bytes,block,id);
    await this.request(id,"/blocks/"+block+"?document_revision_id=-1","PATCH",{
      replace_image:{token,width,height,align:2}
    },validate);
  }
}

const PERMISSION = {
  closed: "关闭链接分享", tenant_readable: "组织内可读", tenant_editable: "组织内可编辑",
  anyone_readable: "互联网可读", anyone_editable: "互联网可编辑",
  partner_tenant_readable: "关联组织可读", partner_tenant_editable: "关联组织可编辑"
};
const PUBLIC = new Set(["anyone_readable", "anyone_editable"]);
const docUrl = id => "https://feishu.cn/docx/" + id;
const titleOf = path => path.split("/").pop().replace(/\.md$/i, "");
const stamp = ms => ms ? new Date(ms).toLocaleString("zh-CN", { hour12: false }) : "暂无记录";
const under = (path, dir) => path === dir || path.startsWith(dir + "/");
const retryable = e => /offline|network|fetch|socket|timed? ?out|ECONN|ENOTFOUND|断网|网络连接|超时|HTTP (408|429|5\d\d)|99991400/i.test(e.message);
const safeReason = e => /https?:|bearer|token|secret[:=]/i.test(e.message) ? "请求未完成，请检查网络与授权。" : String(e.message || "未知错误").slice(0, 180);

function shareRecords(plugin) {
  const history = plugin.state.publications || [];
  const records = new Map();
  const paths = new Map((plugin.state.associations || []).map(x => [x.id, x.path]));
  for (const item of history) {
    if (typeof item?.title !== "string" || !item.title || typeof item.url !== "string") continue;
    let id;
    try { id = documentId(item.url); } catch { continue; }
    const time = item.time || 0;
    if (records.has(id) && records.get(id).time >= time) continue;
    records.set(id, {
      id, title: item.title, url: item.url.trim(), time, path: paths.get(id) || item.path,
      minutePrecision: item.minutePrecision, permission: item.permission
    });
  }
  return [...records.values()].sort((a, b) => b.time - a.time);
}

function matches(file, rows) {
  return rows.filter(r => r.path ? r.path === file.path : r.title === titleOf(file.path));
}

function updatedSince(file, row) {
  return !!(row?.time && file?.stat?.mtime > row.time + (row.minutePrecision ? 59999 : 0));
}

function excluded(plugin, file, raw) {
  if (!file) return false;
  const rules = (plugin.state.excludes || "").split(/[\n,，]/).map(x => x.trim()).filter(Boolean);
  const tags = rules.filter(r => r.startsWith("#"));
  if (rules.some(r => !r.startsWith("#") && under(file.path, r.replace(/^\/+|\/+$/g, "")))) return true;
  if (!tags.length || file.extension !== "md") return false;
  const cache = plugin.app.metadataCache?.getFileCache(file);
  if (!cache) return true;
  const actual = getAllTags(cache) || [];
  return tags.some(t => actual.some(a => a === t || a.startsWith(t + "/")) ||
    (raw != null && (raw.includes(t) || frontmatter(raw).includes(t.slice(1)))));
}

function frontmatter(raw) {
  if (!/^\uFEFF?---[ \t]*\r?\n/.test(raw)) return "";
  const header = raw.match(/^\uFEFF?---[ \t]*\r?\n(?:[\s\S]*?\r?\n)??(?:---|\.\.\.)[ \t]*(?:\r?\n|$)/);
  return header ? header[0] : raw;
}

function checkEditor(app, file, text) {
  for (const { view } of app.workspace.getLeavesOfType("markdown")) {
    if (view.file === file && view.editor) check(view.editor.getValue().replace(/\r\n/g, "\n") === text.replace(/\r\n/g, "\n"),
      "编辑器有未保存的修改，请稍后重试。");
  }
}

function linesDiff(left, right) {
  const a = left.split("\n"), b = right.split("\n"), rows = [];
  let i = 0, j = 0, n = a.length, m = b.length;
  while (i < n && i < m && a[i] === b[i]) rows.push([a[i], b[i++]]);
  j = i;
  while (n > i && m > j && a[n-1] === b[m-1]) { n--; m--; }
  // 大段改写按行展示中段，避免大文件占用过多内存。
  if ((n-i) * (m-j) > 200000 || n-i > 2000 || m-j > 2000) {
    while (i < n || j < m) rows.push([i < n ? a[i++] : null, j < m ? b[j++] : null]);
  } else {
    const start = i, size = m-start+1;
    const dp = Array.from({ length:n-start+1 }, () => new Uint16Array(size));
    for (let x=n-1; x>=start; x--) for (let y=m-1; y>=start; y--) {
      const u = x-start, v = y-start;
      dp[u][v] = a[x] === b[y] ? dp[u+1][v+1]+1 : Math.max(dp[u+1][v], dp[u][v+1]);
    }
    while (i < n || j < m) {
      if (i<n && j<m && a[i]===b[j]) rows.push([a[i++], b[j++]]);
      else if (j===m || (i<n && dp[i-start+1][j-start] >= dp[i-start][j-start+1])) rows.push([a[i++], null]);
      else rows.push([null, b[j++]]);
    }
  }
  while (n < a.length) rows.push([a[n++], b[m++]]);
  return rows;
}

function renderDiff(el, local, cloud) {
  const grid = el.createDiv({cls:"oss-diff"});
  for (const label of ["本地笔记", "飞书正文"]) grid.createEl("strong", {text:label});
  const rows = linesDiff(local, cloud);
  for (const [a,b] of rows.slice(0, 1500)) {
    grid.createDiv({text:a ?? "", cls:a !== b && a != null ? "oss-minus" : ""});
    grid.createDiv({text:b ?? "", cls:a !== b && b != null ? "oss-plus" : ""});
  }
  if (rows.length > 1500) el.createEl("p", {text:"对比只显示前 1500 行。请在原文件中核对全部改动。"});
}

function button(el, label, icon, fn, cls = "") {
  const b = el.createEl("button", { text: label, cls, attr: { type:"button" } });
  prependIcon(b, icon);
  b.onclick = async () => {
    if (b.disabled) return;
    b.disabled = true;
    try { await fn(); } catch (e) { notice(safeReason(e), "circle-alert"); }
    finally { b.disabled = false; }
  };
  return b;
}

function select(el, label, choices) {
  const s = el.createEl("select", {attr:{"aria-label":label}});
  for (const [value,text] of Object.entries(choices)) s.createEl("option", {value,text});
  return s;
}

function panel(plugin, title, icon, wide = false) {
  const m = new Modal(plugin.app);
  m.setTitle(title);
  prependIcon(m.titleEl, icon);
  m.modalEl.addClass("oss-panel");
  if (wide) m.modalEl.addClass("oss-wide");
  m.open();
  return m;
}

function confirmAction(plugin, title, description, label, fn) {
  const m = panel(plugin, title, "circle-alert");
  m.contentEl.createEl("p", {text:description});
  const bar = m.contentEl.createDiv({cls:"oss-actions"});
  button(bar, "取消", "x", () => m.close());
  button(bar, label, "check", async () => { m.close(); await fn(); }, "mod-warning");
}

function linkAction(item, mode) {
  check(documentId(item.url) === item.id, "飞书链接无效。");
  if (mode === "open") {
    window.open(item.url, "_blank", "noopener,noreferrer");
    return;
  }
  const title = item.title.replace(/([\\\[\]])/g, "\\$1");
  const value = mode === "md" ? "[" + title + "](<" + item.url.replace(/>/g, "%3E") + ">)" : item.url;
  return navigator.clipboard.writeText(value).then(() => notice("已复制" + (mode === "md" ? " Markdown " : "") + "链接。", "copy"));
}

async function access(client, id, mode, type = "docx") {
  check(typeof id === "string" && ID.test(id) && ["docx","file"].includes(type), "无效的飞书文档。");
  const route = "/drive/v2/permissions/" + id + "/public?type=" + type;
  if (mode) {
    check(["closed","tenant_readable","anyone_readable"].includes(mode),"不支持这个分享权限。");
    const body = {link_share_entity:mode};
    if (mode === "anyone_readable") body.external_access_entity = "open";
    await call(route, "PATCH", body, await client.getAccessToken());
  }
  const info = (await call(route, "GET", undefined, await client.getAccessToken())).data?.permission_public;
  check(info && Object.hasOwn(PERMISSION, info.link_share_entity), "未能核对链接权限，请到飞书确认。");
  check(!mode || info.link_share_entity === mode, "实际权限与请求不一致，请到飞书核对。");
  return info.link_share_entity;
}

class ObShareSync extends Plugin {

  importHistory(history) {
    check(Array.isArray(history), "找不到 ObShare 的 uploadHistory 记录。");
    const rows = [];
    for (const item of history) {
      if (typeof item?.title !== "string" || !item.title.trim() || /[\r\n\0]/.test(item.title) ||
          typeof item.url !== "string" || typeof item.uploadTime !== "string") continue;
      const url = item.url.trim().split(/[?#]/)[0];
      let id;
      try { id = documentId(url); } catch { continue; }
      if (item.docToken && item.docToken !== id) continue;
      const time = Date.parse(item.uploadTime.replace(" ","T"));
      if (!Number.isFinite(time)) continue;
      rows.push({id,title:item.title,url,time,minutePrecision:/[ T]\d{2}:\d{2}$/.test(item.uploadTime),
        permission:item.permissions?.isPublic===true ? "anyone_readable" : undefined});
    }
    const known = new Set(shareRecords(this).map(r=>r.id));
    const added = rows.sort((a,b)=>b.time-a.time).filter(r=>{
      if (known.has(r.id)) return false;
      known.add(r.id);
      return true;
    });
    if (added.length) {
      const publications = [...(this.state.publications||[]),...added];
      this.app.saveLocalStorage(KEY,{...this.state,publications});
      this.state.publications = publications;
      this.renderStatus();
    }
    return added.length;
  }

  statusFor(file, pair, history) {
    if (this.syncing?.path === file.path) return "syncing";
    if (excluded(this, file)) return "excluded";
    if (pair?.conflict) return "conflict";
    if (pair?.queued) return "offline";
    if (pair) return this.feedback.get(pair) || (pair.failure ? "error" : "linked");
    if (history.length) return updatedSince(file,history[0]) ? "changed" : "shared";
    return "unbound";
  }

  remember(path, result, kind, reason) {
    const row = { path, time:Date.now(), result, kind };
    if (reason) row.reason = reason;
    this.state.activity = [row, ...(this.state.activity || [])].slice(0,100);
    this.save();
  }

  move(file, old) {
    if (!file.path || (file.extension && file.extension !== "md")) return this.detach(old);
    const moved = path => path && under(path,old) ? file.path + path.slice(old.length) : path;
    const links = shareRecords(this);
    let changed = false;
    if (file.extension === "md" && !this.ambiguous(titleOf(old), file)) {
      for (const row of links.filter(r => !r.path && r.title === titleOf(old))) {
        (this.state.associations ||= []).push({id:row.id, path:file.path});
        changed = true;
      }
    }
    const affected = this.state.pairs.filter(p => under(p.path,old));
    if (affected.some(p => this.state.pairs.some(q => p !== q && q.path === moved(p.path)))) {
      this.detach(old);
      return;
    }
    for (const item of [...this.state.pairs, ...(this.state.associations || []), ...(this.state.publications || [])]) {
      for (const record of [item, item.conflict]) {
        if (record?.path && under(record.path,old)) {
          record.path = moved(record.path);
          changed = true;
        }
      }
    }
    if (changed) {
      try { this.save(); }
      catch { this.state.auto = false; notice("新路径保存失败，已暂停自动同步，请核对绑定。","circle-alert"); }
    }
    this.renderStatus();
  }

  ambiguous(title, file) {
    return this.app.vault.getMarkdownFiles().some(other => other !== file && titleOf(other.path) === title);
  }

  setAssociation(row, file) {
    check(file?.extension === "md" && this.app.vault.getFileByPath(file.path) === file, "文件已变化。");
    const associations = (this.state.associations || []).filter(x => x.id !== row.id);
    associations.push({id:row.id, path:file.path});
    this.app.saveLocalStorage(KEY,{...this.state,associations});
    this.state.associations = associations;
    this.renderStatus();
  }

  docs(file) {
    const pair = this.state.pairs.find(p => p.path === file.path);
    const rows = matches(file,shareRecords(this));
    if (pair) rows.unshift({id:pair.id,url:docUrl(pair.id),title:titleOf(file.path),path:file.path,sync:true});
    return rows;
  }

  pick(file, mode) {
    const docs = this.docs(file);
    if (docs.length !== 1 || (!docs[0].path && this.ambiguous(docs[0].title,file))) {
      return this.details(file, mode);
    }
    return linkAction(docs[0], mode);
  }

  retry(automatic = false) {
    const ready = this.state.pairs.filter(p => p.queued && !p.conflict &&
      !excluded(this,this.app.vault.getFileByPath(p.path)));
    if (!ready.length) return automatic ? undefined : notice("没有需要重试的笔记。");
    return this.run(ready, automatic);
  }

  async backup(pair, local, remote) {
    const {adapter,configDir} = this.app.vault;
    const dir = configDir + "/obshare-sync-backups";
    const folder = dir + "/" + pair.id;
    check(adapter && configDir && ID.test(pair.id), "无法保存备份，已停止覆盖。");
    for (const name of [dir, folder]) if (!await adapter.exists(name)) await adapter.mkdir(name);
    const ignore = dir + "/.gitignore";
    if (!await adapter.exists(ignore)) await adapter.write(ignore, "*\n");
    const target = folder + "/" + Date.now() + "-" + crypto.randomUUID() + ".json";
    const contents = JSON.stringify({path:pair.path, local, cloud:remote.text, rev:remote.rev});
    await adapter.write(target, contents);
    check(await adapter.read(target) === contents, "备份未通过校验，已停止覆盖。");
  }

  async backups(pair) {
    const {vault} = this.app;
    const folder = vault.configDir + "/obshare-sync-backups/" + pair.id;
    check(ID.test(pair.id) && await vault.adapter.exists(folder), "此文档还没有备份。");
    const files = (await vault.adapter.list(folder)).files.filter(p =>
      p.startsWith(folder + "/") && /^\d+-[a-f0-9-]+\.json$/.test(p.slice(folder.length+1))).sort().reverse();
    const m = panel(this,"覆盖前备份","history");
    m.contentEl.createEl("p",{text:"恢复会新建笔记，不覆盖原文，也不会自动绑定。"});
    for (const path of files) {
      const row = m.contentEl.createDiv({cls:"oss-actions"});
      row.createSpan({text:stamp(Number(path.slice(folder.length+1).split("-")[0]))});
      for (const [key,label] of [["local","恢复本地"],["cloud","恢复飞书"]]) {
        button(row,label,"file-plus",async()=>{
          const data = JSON.parse(await vault.adapter.read(path));
          check(typeof data[key] === "string" && vault.getFileByPath(pair.path), "找不到原笔记或备份内容。");
          const f = await vault.create(pair.path.slice(0,-3)+".restored-"+Date.now()+".md",data[key]);
          m.close();
          await this.app.workspace.getLeaf("tab").openFile(f);
        });
      }
    }
  }

  async previewSync(pair) {
    const file = this.app.vault.getFileByPath(pair.path);
    check(file && !excluded(this,file), "文件不存在或已排除。");
    const raw = await this.app.vault.read(file);
    check(!excluded(this,file,raw), "此笔记已排除。");
    checkEditor(this.app,file,raw);
    const api = this.client();
    const remote = await api.read(pair.id,await api.revision(pair.id));
    check(remote.block === pair.block && remote.rev >= pair.rev, "代码块或版本不匹配，请核对绑定。");
    const local = markdown(raw);
    const lh = await digest(local), rh = await digest(remote.text);
    const hint = lh === rh ? "两端一致" : pair.conflict || (pair.hash !== lh && pair.hash !== rh) ?
      "双方都修改过，需合并" : lh === pair.hash ? "飞书 → 本地" : "本地 → 飞书";
    const m = panel(this,"同步前对比","columns-2",true);
    m.contentEl.createEl("p",{text:pair.path+" · "+hint+" · 飞书版本 "+remote.rev});
    renderDiff(m.contentEl,local,remote.text);
    button(m.contentEl,"继续同步","refresh-cw",()=>{
      m.close();
      return this.run([pair],false,{preview:true,local:lh,remote:rh,rev:remote.rev});
    },"mod-cta");
  }

  async testConnection(input) {
    const client = this.client();
    await client.getAccessToken();
    if (!input) return "应用认证成功。填入文档链接可检查读取权限。";
    const id = documentId(input);
    const revision = await client.revision(id);
    let scope;
    try { scope = PERMISSION[await access(client,id)]; } catch { scope = "无权查看分享设置"; }
    return "可读取文档 · 版本 "+revision+" · "+scope+"。未写入，编辑权限需单独确认。";
  }

  installActions() {
    const active = fn => () => {
      const file = this.app.workspace.getActiveFile();
      if (file?.extension !== "md") return notice("请打开 Markdown 笔记。");
      Promise.resolve().then(() => fn(file)).catch(e => notice(safeReason(e), "circle-alert"));
    };
    const manage = () => this.dashboard();
    this.addRibbonIcon?.("cloud","飞书文档管理",manage);
    this.addCommand({id:"manage", name:"飞书文档管理", icon:"cloud", callback:manage});
    this.addCommand({id:"activity",name:"查看同步活动和待重试列表",icon:"history",callback:()=>this.activity()});
    this.addCommand({id:"guide",name:"配置向导和连接测试",icon:"settings",callback:()=>this.guide()});
    const actions = [
      ["history","分享历史与同步详情","history",file=>this.details(file)],
      ["share","预览并分享到飞书","share-2",file=>this.sharePreview(file)],
      ["open","打开飞书文档","external-link",file=>this.pick(file,"open")],
      ["copy","复制飞书链接","copy",file=>this.pick(file,"copy")],
      ["markdown","复制 Markdown 链接","link-2",file=>this.pick(file,"md")],
      ["compare","同步前对比","columns-2",file=>{
        const pair = this.state.pairs.find(p=>p.path===file.path);
        if (pair) return this.previewSync(pair);
        notice("只有绑定的 Markdown 笔记可以预览同步差异。");
      }]
    ];
    for (const [id,name,icon,fn] of actions) this.addCommand({id,name,icon,callback:active(fn)});
    const menu = (menu,file) => {
      if (file?.extension !== "md") return;
      menu.addItem(item=>item.setTitle("分享到飞书").setIcon("share-2").onClick(()=>
        this.sharePreview(file).catch(e=>notice(safeReason(e),"circle-alert"))));
    };
    if (this.app.workspace.on) {
      this.registerEvent(this.app.workspace.on("file-menu",menu));
      this.registerEvent(this.app.workspace.on("editor-menu",(m,_,view)=>menu(m,view.file)));
    }
  }

  confirmDetach(pair) {
    confirmAction(this,"解除绑定",pair.path+" 将停止同步，保留本地和飞书原文。","解除绑定",()=>{
      if (this.state.pairs.includes(pair)) this.detach(pair.path);
    });
  }

  itemActions(parent, item, mode) {
    const actions = parent.createDiv({cls:"oss-actions"});
    for (const [key,label,icon] of [["open","打开","external-link"],["copy","复制链接","copy"],["md","Markdown","link-2"]]) {
      button(actions,label,icon,()=>linkAction(item,key),mode===key?"mod-cta":"");
    }
    button(actions,"权限","shield",()=>this.permissionDialog(item));
    return actions;
  }

  details(file, mode) {
    const path = file.path, pair = this.state.pairs.find(p=>p.path===path);
    const rows = matches(file,shareRecords(this));
    const ambiguous = rows.some(r=>!r.path) && this.ambiguous(titleOf(path),file);
    const m = panel(this,titleOf(path),"cloud"), el = m.contentEl;
    const current = () => check(file.path===path && this.app.vault.getFileByPath(path)===file,"文件已变化，请重新打开。");
    const launch = fn => () => { current(); m.close(); return fn(); };
    const status = this.statusFor(file,pair,rows);
    el.createEl("p",{cls:"oss-sub",text:path});
    el.createEl("strong",{text:"同步："+(pair ? STATUS[status][1] : "未绑定")+" · "+(ambiguous?"同名记录 ":"分享 ")+rows.length+" 次"});
    if (pair?.lastAt) el.createEl("p",{text:"上次同步："+stamp(pair.lastAt)+" · "+pair.direction});
    if (pair?.failure) el.createEl("p",{text:"上次失败："+pair.failure,cls:"oss-warning"});
    if (pair?.conflict) el.createEl("p",{text:"冲突副本："+pair.conflict.path,cls:"oss-warning"});
    if (rows.length) el.createEl("p",{text:"最近分享："+stamp(rows[0].time)+(updatedSince(file,rows[0])?" · 本地修改时间较晚，分享内容可能已过期。":"")});
    if (ambiguous) el.createEl("p",{cls:"oss-warning",text:"库中有同名笔记。这些历史记录仅供核对，请选择版本，不会自动绑定。"});
    if (mode) el.createEl("p",{text:"请选择要操作的文档版本。"});
    const bar = el.createDiv({cls:"oss-actions"});
    if (pair) {
      button(bar,pair.conflict?"对比并合并":"立即同步",pair.conflict?"git-merge":"refresh-cw",launch(()=>this.run([pair])),"mod-cta");
      button(bar,"同步前对比","columns-2",launch(()=>this.previewSync(pair)));
      button(bar,"备份与恢复","history",()=>this.backups(pair));
      button(bar,"解除绑定","unlink",launch(()=>this.confirmDetach(pair)));
      el.createEl("h4",{text:"双向同步 · Markdown 源文"});
      this.itemActions(el,this.docs(file)[0],mode);
    } else {
      button(bar,"绑定飞书文档","link-2",launch(()=>new BindModal(this,file).open()),rows.length?"":"mod-cta");
    }
    button(bar,rows.length?"更新分享（另存新版）":"预览并分享","share-2",launch(()=>this.sharePreview(file)));
    button(bar,"全部文档","cloud",launch(()=>this.dashboard()));
    if (!this.state.appId || !this.state.secretName || !this.state.folderToken) button(bar,"配置向导","settings",()=>this.guide());
    if (rows.length) el.createEl("h4",{text:"富文本分享历史 · 不用于双向同步"});
    for (const [i,item] of rows.entries()) {
      const entry = el.createDiv({cls:"oss-card"});
      entry.createEl("strong",{text:(i ? "" : "最新 · ")+stamp(item.time)});
      entry.createDiv({cls:"oss-sub",text:"历史权限："+(PERMISSION[item.permission] || "未记录")+" · "+item.title});
      const buttons = this.itemActions(entry,item,mode);
      if (!item.path) button(buttons,"确认关联","link",()=>{
        current(); this.setAssociation(item,file); m.close();this.details(file);
      });
    }
  }

  catalog() {
    const byName = new Map(), groups = new Map();
    for (const f of this.app.vault.getMarkdownFiles()) {
      const title = titleOf(f.path);
      byName.set(title,byName.has(title)?null:f);
    }
    const group = (key,file) => {
      if (!groups.has(key)) groups.set(key,{key,file,history:[]});
      return groups.get(key);
    };
    for (const pair of this.state.pairs) group(pair.path,this.app.vault.getFileByPath(pair.path)).pair=pair;
    for (const item of shareRecords(this)) {
      const file = item.path ? this.app.vault.getFileByPath(item.path) : byName.get(item.title);
      group(file?.path || item.path || "待确认："+item.title,file).history.push(item);
    }
    return [...groups.values()].map(row=>{
      const {file,pair,history} = row;
      return {...row, status:file ? this.statusFor(file,pair,history) : "missing",
        time:Math.max(pair?.lastAt||0,history[0]?.time||0)};
    });
  }

  dashboard() {
    const m = panel(this,"飞书文档管理","cloud",true), el = m.contentEl;
    const head = el.createDiv({cls:"oss-actions"});
    const q = head.createEl("input",{type:"search",placeholder:"搜索标题或路径",attr:{"aria-label":"搜索文档"}});
    const filter = select(head,"状态",{all:"全部",bound:"已绑定",shared:"有分享记录",pending:"待更新",conflict:"冲突",offline:"待重试",error:"失败",missing:"待确认",excluded:"已排除"});
    const order = select(head,"排序",{time:"最近更新",title:"按标题",state:"按状态"});
    const bar = el.createDiv({cls:"oss-actions"}), list = el.createDiv({cls:"oss-list"});
    const marked = new Set();
    let visible = [];
    const draw = () => {
      list.empty();
      const rows = this.catalog();
      const needle=q.value.trim().toLowerCase(), type=filter.value;
      visible=rows.filter(r=>r.key.toLowerCase().includes(needle) &&
        (type==="all" || (type==="bound" ? !!r.pair : type==="shared" ? r.history.length>0 :
          type==="pending" ? ["pending","changed"].includes(r.status) : type===r.status)));
      visible.sort((a,b)=>order.value==="time" ? b.time-a.time :
        order.value==="state" ? a.status.localeCompare(b.status) : titleOf(a.key).localeCompare(titleOf(b.key),"zh-CN"));
      list.createDiv({cls:"oss-sub",text:"显示 "+visible.length+" / "+rows.length+" 项 · 最近同步或分享时间"});
      for (const row of visible) {
        const {key,file,pair,status,history,time}=row;
        const card=list.createDiv({cls:"oss-card"});
        const line=card.createDiv({cls:"oss-actions"});
        const selectable = pair && file && !["conflict","missing","excluded","syncing"].includes(status);
        if (selectable) {
          const box=line.createEl("input",{type:"checkbox",attr:{"aria-label":"选择 "+key}});
          box.checked=marked.has(pair);
          box.onchange=()=>box.checked ? marked.add(pair) : marked.delete(pair);
        }
        const [icon,label]=STATUS[status] || ["circle-help","待确认"];
        prependIcon(line.createEl("strong",{text:label}),icon);
        line.createSpan({cls:"oss-sub",text:stamp(time)+(pair?.direction?" · "+pair.direction:"")+" · 分享 "+history.length+" 次"});
        card.createDiv({text:key,cls:"oss-name"});
        if (file) {
          button(line,"详情","history",()=>this.details(file));
          button(line,"打开","external-link",()=>this.pick(file,"open"));
          button(line,"复制","copy",()=>this.pick(file,"copy"));
        } else {
          for (const item of history) {
            card.createEl("p",{text:stamp(item.time)});
            const actions=this.itemActions(card,item);
            button(actions,"关联到当前笔记","link",()=>{
              const active=this.app.workspace.getActiveFile();
              check(active?.extension==="md","请在后台打开要关联的笔记。");
              confirmAction(this,"确认历史关联",item.title+" → "+active.path+"。只关联此条分享，不启用同步。","确认关联",()=>{
                this.setAssociation(item,active);draw();
              });
            });
          }
        }
      }
    };
    q.oninput=filter.onchange=order.onchange=draw;
    button(bar,"选择可同步项","list-checks",()=>{
      for (const r of visible) if (r.pair && r.file && !["excluded","conflict","syncing"].includes(r.status)) marked.add(r.pair);
      draw();
    });
    button(bar,"批量同步","refresh-cw",()=>{
      const selected=visible.filter(r=>marked.has(r.pair) && !r.pair.conflict && r.file && !excluded(this,r.file)).map(r=>r.pair);
      check(selected.length,"请勾选可同步的笔记。");
      confirmAction(this,"批量双向同步",selected.map(p=>p.path).join("\n")+"\n只处理上述笔记，遇到冲突保留两份。","同步 "+selected.length+" 篇",async()=>{
        await this.run(selected); marked.clear(); draw();
      });
    },"mod-cta");
    button(bar,"活动与重试","history",()=>this.activity());
    button(bar,"公开检查","shield",()=>this.audit());
    button(bar,"配置向导","settings",()=>this.guide());
    button(bar,"刷新","rotate-cw",draw);
    draw();
  }

  activity() {
    const m=panel(this,"同步活动与待重试列表","history"), el=m.contentEl;
    const pending=this.state.pairs.filter(p=>p.queued);
    el.createEl("p",{text:"等待重试 "+pending.length+" 篇。自动同步开启后，联网或定时检查时重试。"});
    for (const p of pending) el.createDiv({text:p.path+" · "+p.failure});
    if (pending.length) button(el,"立即重试","refresh-cw",async()=>{await this.retry();m.close();this.activity();});
    for (const entry of this.state.activity || []) {
      const box=el.createDiv({cls:"oss-card"});
      box.createEl("strong",{text:stamp(entry.time)+" · "+entry.kind});
      box.createDiv({text:entry.path+" · "+(entry.reason||entry.result)});
    }
  }

  guide() {
    const m=panel(this,"配置向导","settings"), el=m.contentEl;
    el.createEl("p",{text:"1. 在 ObShare Sync 设置中填写飞书自建应用的 App ID，在 Obsidian 密钥库选择 App Secret。发布和同步共用此应用，不需要其他插件。"});
    el.createEl("p",{text:"2. 同步需要 docx:document 和目标文档编辑权限。发布还需填写分享文件夹链接，授予应用文件夹写入、上传、导入、管理链接权限及清理临时文件的权限。"});
    el.createEl("p",{text:"3. 新建可信的私有空白文档，复制 /docx/ 链接。点击笔记底部的飞书入口进行绑定。不要绑定已有富文档。"});
    el.createEl("p",{text:"覆盖非空内容前，插件在库配置目录的 obshare-sync-backups 下保存双方明文。备份不会自动清理，请检查其他同步工具是否会上传此目录。"});
    const input=el.createEl("input",{type:"url",placeholder:"可选：飞书文档链接",attr:{"aria-label":"检查访问权限"}});
    const bar=el.createDiv({cls:"oss-actions"});
    const result=el.createDiv({attr:{role:"status"}});
    button(bar,"测试连接","plug",async()=>{
      result.setText("检查中…");
      try { result.setText(await this.testConnection(input.value.trim())); }
      catch(e) { result.setText(safeReason(e)); }
    });
    button(bar,"导入旧分享历史","file-input",()=>{
      const picker = document.createElement("input");
      picker.type = "file";
      picker.accept = ".json";
      picker.onchange = async()=>{
        const file = picker.files?.[0];
        if (!file || this.stopped) return;
        try {
          check(file.size<=10*1024*1024,"请选择小于 10 MiB 的配置文件。");
          const data = JSON.parse(await file.text());
          if (!this.stopped) result.setText("新增 "+this.importHistory(data?.uploadHistory)+" 条记录，已跳过重复和无效项。");
        } catch (e) { result.setText(e instanceof SyntaxError ? "文件不是有效的 JSON。" : safeReason(e)); }
      };
      picker.click();
    });
    el.createEl("p",{cls:"oss-sub",text:"可选择原版 ObShare 的 data.json，仅导入分享记录。不会复制凭证、自动绑定、改变权限或上传文件。"});
    button(bar,"打开设置","settings",()=>{m.close();this.app.setting.open();this.app.setting.openTabById(this.manifest.id);});
  }

  permissionDialog(item) {
    const m=panel(this,"管理链接权限","shield"),el=m.contentEl;
    el.createEl("p",{text:item.title+" · "+(item.sync?"同步文档":stamp(item.time))});
    el.createEl("p",{text:"关闭链接不移除现有协作者。互联网可读会允许外部访问。只修改此文档，不改变其他版本或附件。"});
    const state=el.createDiv({attr:{role:"status"},text:"点击检查读取当前权限。"});
    const bar=el.createDiv({cls:"oss-actions"});
    let checked;
    button(bar,"检查权限","shield-check",async()=>{
      checked=await access(this.client(),item.id);
      state.setText("当前："+PERMISSION[checked]);
    });
    const opt=select(bar,"新链接权限",{closed:PERMISSION.closed,tenant_readable:PERMISSION.tenant_readable,anyone_readable:PERMISSION.anyone_readable});
    button(bar,"更改权限","shield",()=>{
      check(checked,"请先检查当前权限。");
      const next=opt.value, expected=checked;
      confirmAction(this,"确认更改链接权限",item.title+"："+PERMISSION[expected]+" → "+PERMISSION[next],"确认更改",async()=>{
        const client=this.client();
        check(await access(client,item.id)===expected,"权限已变化，请重新核对。");
        checked=await access(client,item.id,next);
        state.setText("已核对："+PERMISSION[checked]);
      });
    });
  }

  audit() {
    const m=panel(this,"公开链接检查","shield"), el=m.contentEl;
    const items=new Map(shareRecords(this).map(r=>[r.id,r]));
    for (const pair of this.state.pairs) items.set(pair.id,{id:pair.id,title:pair.path,sync:true,url:docUrl(pair.id)});
    el.createEl("p",{text:"本地曾标记互联网可读："+[...items.values()].filter(r=>PUBLIC.has(r.permission)).length+" 条。实际权限以飞书为准。只查询已知文档，不扫描云空间。"});
    const list=el.createDiv();
    button(el,"在线检查 "+items.size+" 篇","shield-check",async()=>{
      list.empty();
      let count=0, unknown=0;
      const summary=list.createEl("strong",{attr:{role:"status"}});
      for (const item of items.values()) {
        if (this.stopped || !m.modalEl.isConnected) break;
        const row=list.createDiv({cls:"oss-card"});
        let label;
        try {
          const mode=await access(this.client(),item.id);
          label=PERMISSION[mode];
          if (PUBLIC.has(mode)) { count++;row.addClass("oss-warning"); }
        } catch (e) { label="未确认："+safeReason(e); unknown++; }
        row.createDiv({text:item.title+" · "+label});
        this.itemActions(row,item);
        summary.setText("互联网可访问 "+count+"，未确认 "+unknown);
        await new Promise(resolve=>setTimeout(resolve,400));
      }
    });
  }


  async planShare(file) {
    check(file?.extension==="md" && !excluded(this,file),"此笔记已排除，不能分享。");
    const raw=await this.app.vault.read(file);
    check(!excluded(this,file,raw),"此笔记已排除，不能分享。");
    checkEditor(this.app,file,raw);
    const cache=this.app.metadataCache.getFileCache(file);
    check(cache,"笔记还没有完成索引，请稍后再试。");
    const yaml=frontmatter(raw);
    const files=new Map(), links=[];
    for (const ref of [...(cache.links||[]),...(cache.embeds||[])]) {
      const start=ref.position.start.offset, end=ref.position.end.offset;
      if (start<yaml.length) continue;
      check(raw.slice(start,end)===ref.original,"索引与笔记不一致，请保存后重试。");
      const dest=this.app.metadataCache.getFirstLinkpathDest(ref.link.split("#")[0],file.path);
      if (!dest || dest===file || dest.path.split("/").some(x=>x.startsWith("."))) continue;
      const type=dest.extension==="md" ? "notes" : /\.(png|jpe?g|gif|webp|bmp)$/i.test(dest.path) ? "images" : "files";
      if (!files.has(dest.path)) files.set(dest.path,{file:dest,path:dest.path,type,blocked:excluded(this,dest),
        mtime:dest.stat.mtime, size:dest.stat.size});
      links.push({start,end,path:dest.path});
    }
    const {folderToken,appId,secretName}=this.state;
    return {file,path:file.path,raw,yaml,folderToken,appId,secretName,files:[...files.values()],links:links.sort((a,b)=>b.start-a.start)};
  }

  sharePreview(file) {
    return this.planShare(file).then(plan=>{
      const m=panel(this,"分享预览","share-2",true), el=m.contentEl;
      el.createEl("strong",{text:"当前笔记 · "+file.path});
      el.createEl("p",{text:"始终另存为新富文档，不覆盖旧链接。只处理勾选的直接引用，不递归。未上传的链接文字仍在正文中。图片和附件不参与后续同步。"});
      const options={yaml:false,selected:new Set(),mode:"closed"};
      const toggles=el.createDiv();
      function tick(parent,label,onChange,disabled=false) {
        const row=parent.createEl("label",{cls:"oss-option"});
        const box=row.createEl("input",{type:"checkbox"});
        box.disabled=disabled;
        box.onchange=()=>onChange(box.checked);
        row.createSpan({text:label});
        return box;
      }
      if (plan.yaml || plan.files.some(item=>item.type==="notes")) tick(toggles,"包含 YAML 属性（当前笔记和所选笔记）",v=>{options.yaml=v;refresh();});
      for (const [key,label] of [["notes","引用笔记"],["images","图片"],["files","附件"]]) {
        const entries=plan.files.filter(item=>item.type===key);
        const group=toggles.createEl("details");
        group.createEl("summary",{text:label+" · "+entries.length});
        for (const item of entries) {
          tick(group,item.path+(item.blocked?"（已排除）":""), v=>{
            if(v) options.selected.add(item.path); else options.selected.delete(item.path);
            refresh();
          },item.blocked);
        }
      }
      const scope=el.createDiv({cls:"oss-actions"});
      scope.createSpan({text:"主文档链接权限"});
      const mode=select(scope,"链接权限",{closed:"关闭链接分享",tenant_readable:"组织内可读",anyone_readable:"互联网可读"});
      el.createEl("p",{cls:"oss-sub",text:"上传到设置中的分享文件夹，文件夹成员仍可能有权访问。引用文档和附件会关闭链接分享。失败时部分内容可能已上传，请到飞书核对。"});
      const summary=el.createEl("strong",{attr:{role:"status"}});
      const preview=el.createEl("pre",{cls:"oss-source"});
      function refresh(){
        summary.setText("本次上传：当前笔记 + "+options.selected.size+" 个引用文件 · "+PERMISSION[mode.value]);
        preview.setText(options.yaml?plan.raw:plan.raw.slice(plan.yaml.length));
      }
      mode.onchange=refresh;refresh();
      const bar=el.createDiv({cls:"oss-actions"});
      button(bar,"取消","x",()=>m.close());
      button(bar,"确认分享","share-2",()=>{
        const selected=new Set(options.selected), opts={yaml:options.yaml,selected,mode:mode.value};
        const send=async()=>{m.close();await this.publish(plan,opts);this.details(file);};
        if (PUBLIC.has(opts.mode)) return confirmAction(this,"允许互联网阅读？","任何拿到主文档链接的人都能阅读正文和内嵌图片。","确认公开",send);
        return send();
      },"mod-cta");
    });
  }

  async publish(plan, options) {
    check(!this.publishing && !this.stopped,"分享正在进行或插件已停用。");
    const client=this.client();
    const folder=plan.folderToken;
    check(typeof folder==="string" && ID.test(folder),"请在 ObShare Sync 设置中填写飞书分享文件夹链接。");
    check(["closed","tenant_readable","anyone_readable"].includes(options.mode),"无效的分享权限。");
    check(!/[\r\n"]/.test(plan.file.name),"请移除文件名中的引号或换行。");
    const {vault}=this.app;
    const selected=plan.files.filter(item=>options.selected.has(item.path));
    const validate = (item,raw) => {
      check(!this.stopped && this.client()===client && this.state.folderToken===folder &&
        this.state.appId===plan.appId && this.state.secretName===plan.secretName,
        "分享配置已改变，请重新预览。");
      check(vault.getFileByPath(item.path)===item.file && item.file.path===item.path &&
        !excluded(this,item.file,raw) && !item.blocked, "文件已变化或被排除，请重新预览。");
      if (item !== plan) check(item.mtime===item.file.stat.mtime && item.size===item.file.stat.size,
        "引用文件已变化，请重新预览。");
      if (raw!==undefined) checkEditor(this.app,item.file,raw);
    };
    const ensureMain = async()=>{
      check(await vault.read(plan.file)===plan.raw,"笔记已变化，请重新预览。");
      validate(plan,plan.raw);
    };
    const body=(s)=>options.yaml?s:s.slice(frontmatter(s).length);
    const uploaded=new Map();
    const publishNote=async (item, content, images, scope)=>{
      check(content.trim(),"分享内容为空。");
      const name=item.file.name;
      const tmp=await client.uploadFile(name,new TextEncoder().encode(content).buffer,folder);
      let result;
      try {
        result=await client.importMarkdown(name,tmp,folder);
      } finally {
        try { await call("/drive/v1/files/"+tmp+"?type=file","DELETE",undefined,await client.getAccessToken()); }
        catch { notice("临时 Markdown 文件未清理，请在飞书中检查。","circle-alert"); }
      }
      check(typeof result?.url==="string" && documentId(result.url)===result.token,"飞书未返回有效链接。");
      const row={id:result.token,path:item.path,title:titleOf(item.path),url:result.url,time:Date.now()};
      (this.state.publications ||= []).unshift(row);
      try { row.permission=await access(client,row.id,"closed"); }
      finally { this.save(); }
      // 完整导入也会返回 _pod_name，其他提示仍需人工核对。
      check(result.extra == null || (Array.isArray(result.extra) && result.extra.every(flag=>flag==="_pod_name")),
        "飞书导入可能截断内容。已保留新文档链接，请核对后分享。");
      if (images.length) {
        const blocks=await client.imageBlocks(row.id);
        check(blocks.length===images.length,"未能确认图片位置，已停止上传图片。新文档链接已保留。");
        for (const [i,img] of images.entries()) {
          validate(img);
          const data=await vault.readBinary(img.file);
          validate(img);
          await client.replaceImage(row.id,blocks[i].block_id,img.file,data,()=>validate(img));
        }
      }
      if (scope!=="closed") {
        await ensureMain();
        row.permission=await access(client,row.id,scope);
        this.save();
      }
      return result.url;
    };
    this.publishing=true;
    try {
      await ensureMain();
      check(body(plan.raw).trim(),"没有可分享的正文，请检查 YAML 选项。");
      for (const item of selected) {
        validate(item);
        check(!/[\r\n"]/.test(item.file.name),"请移除文件名中的引号或换行。");
        if (item.type!=="notes") check(item.size<=20*1024*1024,"单个图片或附件不能超过 20 MiB。");
      }
      for (const item of selected) {
        if (item.type==="images") continue;
        await ensureMain();
        if (item.type==="notes") {
          const raw=await vault.read(item.file);
          validate(item,raw);
          uploaded.set(item.path,await publishNote(item,body(raw),[],"closed"));
        } else {
          const bytes=await vault.readBinary(item.file);
          validate(item);
          const token=await client.uploadFile(item.file.name,bytes,folder);
          await access(client,token,"closed","file");
          uploaded.set(item.path,"https://feishu.cn/file/"+token);
        }
      }
      let text=plan.raw;
      const images=[];
      for (const ref of plan.links) {
        const item=selected.find(x=>x.path===ref.path);
        const name=titleOf(ref.path).replace(/[[\]\\]/g,"");
        let replacement;
        if (item?.type==="images") {
          images.unshift(item);
          replacement="!["+name+"]("+encodeURIComponent(item.file.name)+")";
        } else if (item) replacement="["+name+"]("+uploaded.get(item.path)+")";
        else if (text[ref.start]==="!") replacement=name;
        if (replacement!==undefined) text=text.slice(0,ref.start)+replacement+text.slice(ref.end);
      }
      await ensureMain();
      await publishNote(plan,body(text),images,options.mode);
      this.remember(plan.path,"已另存富文档","分享");
      this.renderStatus();
      if (!this.state.quiet) notice("已分享，旧版本和原笔记均保留。","cloud-upload");
    } catch(e) {
      this.remember(plan.path,"分享未完成","错误",safeReason(e));
      throw e;
    } finally { this.publishing=false; }
  }
  onload() {
    this.stopped = false;
    this.state = { appId: "", secretName: "", folderToken: "", auto: false, pairs: [] };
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
      this.state = { ...this.state, ...saved, auto: saved.auto === true };
      if (saved.useOriginal === true) {
        this.state.auto = false;
        notice("原版认证已停用，自动同步已关闭。请在 ObShare Sync 设置中核对应用和密钥。","circle-alert");
      }
      delete this.state.useOriginal;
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
    this.installActions();

    this.feedback = new WeakMap();
    const bar = this.addStatusBarItem?.();
    if (bar) {
      this.status = bar.createEl("button", { cls: "clickable-icon obshare-sync-status" });
      this.status.onclick = () => {
        const file = this.app.workspace.getActiveFile();
        if (file?.extension === "md") this.details(file);
      };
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
      this.registerEvent(this.app.vault.on("modify", file => {
        if (file === this.app.workspace.getActiveFile() && !this.activePair()) refresh();
        else markEdited(file);
      }));
      this.registerEvent(this.app.workspace.on("editor-change", (_, info) => markEdited(info.file)));
      refresh();
    }
    this.registerEvent(this.app.vault.on("delete", file => this.detach(file.path)));
    this.registerEvent(this.app.vault.on("rename", (file, oldPath) => this.move(file, oldPath)));
    this.registerDomEvent?.(window,"online", () => {
      if (this.state.auto && this.state.pairs.some(p => p.queued)) void this.retry(true);
    });
    this.app.workspace.onLayoutReady(() => {
      this.renderStatus();
      if (!this.stopped) this.registerInterval(window.setInterval(() => {
        if (this.state.auto) void this.run(this.state.pairs.filter(p => !p.conflict &&
          !excluded(this,this.app.vault.getFileByPath(p.path))), true);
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
    const rows = matches(file,shareRecords(this));
    const state = this.statusFor(file,pair,rows);
    const [icon, label] = STATUS[state];
    const count = rows.length ? (state === "shared" ? " " : " · 分享 ") + rows.length + " 次" : "";
    const text = "飞书 · " + label + count;
    if (button.dataset.state === state && button.dataset.label === text) return;
    button.dataset.state = state;
    button.dataset.label = text;
    button.disabled = state === "syncing";
    button.setText(text);
    prependIcon(button, icon);
    button.setAttribute("aria-label", button.disabled ? "飞书正在同步" : text + "，查看分享历史、" + (pair ? "同步和备份" : "绑定当前笔记"));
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
          if (!pair.conflict && this.state.pairs.includes(pair) && (pair.queued || pair.failure)) {
            delete pair.queued; delete pair.failure; this.save();
          }
          if (result && (!automatic || pair.conflict || result.icon !== "circle-check")) {
            const kind = pair.conflict ? "冲突" : result.merged ? "合并" : result.pulled ? "下载" : result.icon === "cloud-upload" ? "上传" : "检查";
            this.remember(pair.path,result.text,kind);
            if (pair.conflict || (!automatic && !this.state.quiet)) notice(pair.path+"："+result.text, result.icon);
          }
        } catch (err) {
          this.feedback.set(pair, "error");
          const reason = safeReason(err);
          const waiting = retryable(err) && this.state.pairs.includes(pair) && !pair.conflict;
          const repeated = automatic && pair.failure === reason;
          if (this.state.pairs.includes(pair)) {
            pair.failure = reason;
            pair.queued = waiting;
          }
          if (!repeated) {
            try { this.remember(pair.path,"失败","错误",reason); } catch { this.state.auto = false; }
            notice(pair.path+"："+reason+(waiting ? " 已列入待重试。" : ""), "circle-alert");
          }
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
    check(!excluded(this,file), "此笔记已排除，不会同步。");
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
    check(!excluded(this,file,raw), "此笔记已排除，不会同步。");
    const verify = text => {
      valid();
      check(!excluded(this,file,text), "此笔记已排除，不会同步。");
      check(text === raw, "本地内容刚被修改，已取消本次写入。");
      checkEditor(this.app,file,text);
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
    if (resolution) {
      check(resolution.local === localHash && resolution.remote === remoteHash &&
        resolution.rev === remote.rev, "确认期间内容发生变化，请重新同步。");
      if (resolution.preview) resolution = null;
    }
    let hash = localHash;
    let target = remote;
    let conflict = false;
    let result = { text: "两端一致。", icon: "circle-check" };
    if (local !== remote.text) {
      check(binding || (local.trim() && remote.text.trim()), "一端内容已清空，不会自动清空另一端。请手动核对。");
      if (resolution) check(pair.conflict?.hash === remoteHash, "确认期间内容发生变化，请重新同步。");
      const choice = resolution?.choice;
      const chosen = choice === "remote" ? remote.text : choice === "manual" ? markdown(resolution.text) : local;
      const push = resolution ? chosen !== remote.text : binding ? !remote.text : !pair.conflict && pair.hash === remoteHash;
      const pull = resolution ? chosen !== local : binding ? !local : !pair.conflict && pair.hash === localHash;
      if (push || pull) {
        if (push) check(!excluded(this,file,chosen),"合并内容包含排除标签，已取消上传。");
        check((push ? chosen : remote.text).trim(), "不能用空白内容覆盖文档。");
        if (local && remote.text) {
          await this.backup(pair,raw,remote);
          await verifyLocal();
        }
      }
      if (push) {
        target = await api.write(id, remote, chosen, verifyLocal);
        conflict = !!target.concurrent;
        hash = await digest(chosen);
        result = { text: "已更新飞书代码块。", icon: "cloud-upload" };
      }
      if (pull && !conflict) {
        const incoming = resolution ? chosen : remote.text;
        check(await api.revision(id) === target.rev, "飞书内容刚被修改，请重新同步。");
        await vault.process(file, current => {
          verify(current);
          return raw.includes("\r\n") ? incoming.replace(/\n/g, "\r\n") : incoming;
        });
        check(markdown(await vault.read(file)) === incoming, "回写时本地内容发生变化，未更新同步记录。请检查两端内容。");
        hash = await digest(incoming);
        result = { text: push ? "已更新两端的合并结果。" : "已更新本地笔记。", icon: "cloud-download", pulled: true, merged:push };
      } else if (!push) {
        if (pair.conflict?.hash === remoteHash && vault.getFileByPath(pair.conflict.path)) {
          new MergeModal(this, pair, { local:localHash, remote:remoteHash, rev:remote.rev },local,remote.text).open();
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
      next.conflict = { path: copy, hash: target.concurrent ? hash : remoteHash };
      result = { text: `检测到并发修改，已暂停。飞书副本：${copy}。合并到原笔记后手动同步。`, icon: "git-merge" };
    } else {
      if (pair.hash === hash && pair.rev === target.rev && !pair.conflict) return result;
      next.hash = hash;
      next.lastAt = Date.now();
      next.direction = result.merged ? "两端合并" : result.pulled ? "飞书 → 本地" : result.icon === "cloud-upload" ? "本地 → 飞书" : "两端一致";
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
    this.contentEl.createEl("p", { text: "仅绑定可信私有文档，编辑者的修改会写回本地。覆盖非空内容前会在库配置目录内保存双方明文备份。不同步附件，不改变分享权限。已有富文本分享请从详情页打开。" });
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
  constructor(plugin, pair, resolution, local, cloud) {
    super(plugin.app);
    this.setTitle("确认已合并冲突");
    prependIcon(this.titleEl, "git-merge");
    this.modalEl.addClass("oss-panel","oss-wide");
    this.contentEl.createEl("p", { text: "原笔记："+pair.path+" · 飞书副本："+pair.conflict.path+"。覆盖前将备份双方内容，关闭窗口则继续暂停。" });
    renderDiff(this.contentEl,local,cloud);
    const resolve = (choice, text) => {
      this.close();
      return plugin.run([pair],false,{...resolution,choice,text});
    };
    const bar = this.contentEl.createDiv({cls:"oss-actions"});
    const manual = this.contentEl.createEl("details");
    manual.createEl("summary",{text:"手动合并"});
    const draft = manual.createEl("textarea",{cls:"oss-edit",attr:{"aria-label":"合并结果"}});
    draft.value = local;
    button(bar,"保留本地","cloud-upload",()=>resolve("local"));
    button(bar,"保留飞书","cloud-download",()=>resolve("remote"));
    button(bar,"稍后处理","clock",()=>this.close());
    new Setting(manual).addButton(b => action(b, "取消", "x").onClick(() => this.close()))
      .addButton(b => action(b, "提交合并结果", "check").setWarning().onClick(() => resolve("manual",draft.value)));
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
    setting(el, "首次使用", "settings").setDesc("查看配置步骤、测试连接或检查文档权限。")
      .addButton(b=>action(b,"配置向导","plug").onClick(()=>plugin.guide()));
    setting(el, "分享与同步", "cloud").setDesc("管理绑定、分享历史、公开链接、备份和待重试笔记。")
      .addButton(b=>action(b,"文档管理","cloud").onClick(()=>plugin.dashboard()));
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
    setting(el,"分享文件夹","folder").setDesc("粘贴飞书 /drive/folder/ 链接或文件夹标识。仅发布时需要。")
      .addText(t=>t.setValue(state.folderToken||"").onChange(v=>change("folderToken",folderId(v))));
    setting(el,"安静模式","bell-off").setDesc("隐藏操作成功提示，仍显示错误和冲突。")
      .addToggle(t=>t.setValue(state.quiet===true).onChange(v=>change("quiet",v)));
    setting(el,"排除目录和标签","shield").setDesc("每行一项：目录路径、笔记路径或 #标签。对分享和同步生效。")
      .addTextArea(t=>t.setValue(state.excludes||"").setPlaceholder("Private\n#private").onChange(v=>{change("excludes",v);plugin.renderStatus();}));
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
