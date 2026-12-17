/* Outlook Kanban – Todoist-style board + Eisenhower matrix for your Microsoft To Do tasks.
   All task data lives in your normal To Do / Outlook tasks (Microsoft Graph). Only board settings
   (columns, names, theme, language) are stored separately; they roam with your mailbox in Outlook. */
(function () {
  "use strict";

  // ---------- Config ----------
  const CFG = window.KANBAN_CONFIG || {};
  const PARAMS = new URLSearchParams(location.search);
  const DEMO = PARAMS.has("demo") || !CFG.clientId || /PASTE/i.test(CFG.clientId);
  const SCOPES = ["User.Read", "Tasks.ReadWrite"]; // no mailbox access: the open email is read through Outlook itself
  const GRAPH = "https://graph.microsoft.com/v1.0";
  const URGENT = "Urgent";
  const PARENT_APP = "Kanban parent"; // linked resource on a sub-task that points to its parent task
  const MOVED = "Moved"; // set on the original task after it was copied to another list
  const BOARD_PREFIX = CFG.categoryPrefix || "Board: ";
  const DONE_DAYS = CFG.doneDays || 14;
  const MAX_SIMPLE_UPLOAD = 3 * 1024 * 1024 - 1024;

  // Column/quadrant names are null until you rename them, so they follow the UI language.
  const DEFAULT_SETTINGS = {
    columns: [
      { id: "todo", name: null, kind: "status", status: "notStarted", color: "#8a8886" },
      { id: "doing", name: null, kind: "status", status: "inProgress", color: "#2564cf" },
      { id: "done", name: null, kind: "status", status: "completed", color: "#107c10" }
    ],
    quads: {}, theme: "auto", lang: "auto"
  };

  // ---------- State ----------
  const S = {
    lists: [], tasks: [], settings: clone(DEFAULT_SETTINGS),
    view: "board", search: "", listFilter: "", labelFilter: "",
    openId: null, inOutlook: false, item: null, user: ""
  };

  // ---------- i18n ----------
  const I18N = window.KANBAN_I18N || { en: {} };
  let LANG = "en";
  function pickLang() {
    const want = S.settings.lang || "auto";
    if (want !== "auto" && I18N[want]) return want;
    let l = "";
    try { if (S.inOutlook) l = Office.context.displayLanguage || ""; } catch (e) {}
    l = (l || navigator.language || "en").slice(0, 2).toLowerCase();
    return I18N[l] ? l : "en";
  }
  function t(key, vars) {
    let s = (I18N[LANG] && I18N[LANG][key]) || I18N.en[key] || key;
    if (vars) for (const k in vars) s = s.split("{" + k + "}").join(vars[k]);
    return s;
  }
  const LOCALE = () => (LANG === "pl" ? "pl-PL" : "en-GB");
  function applyI18n() {
    document.documentElement.lang = LANG;
    document.querySelectorAll("[data-i18n]").forEach((e) => (e.textContent = t(e.dataset.i18n)));
    document.querySelectorAll("[data-i18n-ph]").forEach((e) => (e.placeholder = t(e.dataset.i18nPh)));
    document.querySelectorAll("[data-i18n-title]").forEach((e) => (e.title = t(e.dataset.i18nTitle)));
    fillSelect($("dRepeat"), [["", t("rec_none")], ["daily", t("rec_daily")], ["weekdays", t("rec_weekdays")], ["weekly", t("rec_weekly")], ["monthly", t("rec_monthly")], ["yearly", t("rec_yearly")]], $("dRepeat").value);
    if (DEMO) $("banner").textContent = t("demo_banner");
  }
  const colName = (c) => c.name || t("col_" + c.id);
  const quadName = (q) => (S.settings.quads && S.settings.quads[q]) || t("q" + q);

  // ---------- Theme ----------
  function officeIsDark() {
    try {
      const c = Office.context.officeTheme && Office.context.officeTheme.bodyBackgroundColor;
      if (!c) return null;
      const n = parseInt(c.replace("#", ""), 16), r = n >> 16, g = (n >> 8) & 255, b = n & 255;
      return 0.2126 * r + 0.7152 * g + 0.0722 * b < 128;
    } catch (e) { return null; }
  }
  function applyTheme() {
    let th = S.settings.theme || "auto";
    if (th === "auto") {
      const od = S.inOutlook ? officeIsDark() : null;
      th = (od == null ? matchMedia("(prefers-color-scheme: dark)").matches : od) ? "dark" : "light";
    }
    document.documentElement.dataset.theme = th;
    $("btnTheme").textContent = { auto: "◐", light: "☀", dark: "☾" }[S.settings.theme || "auto"];
  }

  // ---------- Small helpers ----------
  const $ = (id) => document.getElementById(id);
  function clone(o) { return JSON.parse(JSON.stringify(o)); }
  function el(tag, attrs, ...kids) {
    const e = document.createElement(tag);
    if (attrs) for (const [k, v] of Object.entries(attrs)) {
      if (v == null || v === false) continue;
      if (k === "class") e.className = v;
      else if (k.startsWith("on")) e.addEventListener(k.slice(2), v);
      else if (k === "style") e.style.cssText = v;
      else e.setAttribute(k, v === true ? "" : v);
    }
    for (const k of kids.flat()) if (k != null && k !== false) e.append(k.nodeType ? k : document.createTextNode(String(k)));
    return e;
  }
  let toastTimer;
  function toast(msg, ms = 2600) {
    const x = $("toast"); x.textContent = msg; x.classList.remove("hidden");
    clearTimeout(toastTimer); toastTimer = setTimeout(() => x.classList.add("hidden"), ms);
  }
  function fail(e) { console.error(e); toast("⚠ " + (e && e.message ? e.message : e), 5000); }
  const pad = (n) => String(n).padStart(2, "0");
  function ymd(d) { return d.getFullYear() + "-" + pad(d.getMonth() + 1) + "-" + pad(d.getDate()); }
  function todayYmd() { return ymd(new Date()); }
  function addDays(d, n) { const x = new Date(d); x.setDate(x.getDate() + n); return x; }
  function parseYmd(s) { const [y, m, d] = s.split("-").map(Number); return new Date(y, m - 1, d); }
  const DAYS = ["sunday", "monday", "tuesday", "wednesday", "thursday", "friday", "saturday"];
  function fileToBase64(file) {
    return new Promise((res, rej) => { const r = new FileReader(); r.onload = () => res(String(r.result).split(",")[1]); r.onerror = rej; r.readAsDataURL(file); });
  }
  function nowStamp() { const d = new Date(); return pad(d.getDate()) + "." + pad(d.getMonth() + 1) + " " + pad(d.getHours()) + ":" + pad(d.getMinutes()); }
  function fillSelect(sel, opts, val) { sel.replaceChildren(...opts.map(([v, l]) => el("option", { value: v }, l))); if (val != null) sel.value = val; }

  // ---------- Task model ----------
  const cats = (x) => x.categories || [];
  const isDone = (x) => x.status === "completed";
  // Quadrants can be stored two ways: as To Do lists (one list per quadrant, set in Settings),
  // or – for tasks on other lists – as star (Important) + "Urgent" category.
  function quadLists() { const m = S.settings.quadLists; return m && Object.values(m).some(Boolean) ? m : null; }
  function quadOfList(listId) { const m = quadLists(); if (!m) return 0; for (const q of [1, 2, 3, 4]) if (m[q] && m[q] === listId) return q; return 0; }
  function quadOf(x) {
    const ql = quadOfList(x.listId); if (ql) return ql;
    const imp = x.importance === "high", urg = cats(x).includes(URGENT);
    return imp && urg ? 1 : imp ? 2 : urg ? 3 : 4;
  }
  function quadPatch(x, q) {
    const c = cats(x).filter((k) => k !== URGENT);
    if (q === 1 || q === 3) c.push(URGENT);
    return { importance: q === 1 || q === 2 ? "high" : "normal", categories: c };
  }
  function labelsOf(x) { return cats(x).filter((c) => c !== URGENT && c !== MOVED && !c.startsWith(BOARD_PREFIX)); }
  function withLabels(x, labels) { return cats(x).filter((c) => c === URGENT || c.startsWith(BOARD_PREFIX)).concat(labels.filter(Boolean)); }
  function dueOf(x) { return x.dueDateTime && x.dueDateTime.dateTime ? x.dueDateTime.dateTime.slice(0, 10) : ""; }
  function dueObj(d) { return d ? { dateTime: d + "T00:00:00", timeZone: "UTC" } : null; }
  function reminderOf(x) {
    if (!x.isReminderOn || !x.reminderDateTime) return "";
    const tz = x.reminderDateTime.timeZone || "UTC";
    const d = new Date(x.reminderDateTime.dateTime.replace(/\.\d+$/, "") + (tz === "UTC" ? "Z" : ""));
    return isNaN(d) ? "" : pad(d.getHours()) + ":" + pad(d.getMinutes());
  }
  function reminderPatch(dateYmd, hhmm) {
    if (!hhmm) return { isReminderOn: false };
    const [h, m] = hhmm.split(":").map(Number);
    const d = parseYmd(dateYmd || todayYmd()); d.setHours(h, m, 0, 0);
    return { isReminderOn: true, reminderDateTime: { dateTime: d.toISOString().replace("Z", ""), timeZone: "UTC" } };
  }
  function recurOf(x) {
    const p = x.recurrence && x.recurrence.pattern; if (!p) return "";
    if (p.type === "daily") return "daily";
    if (p.type === "weekly") return (p.daysOfWeek || []).length === 5 ? "weekdays" : "weekly";
    if (/Monthly$/.test(p.type)) return "monthly";
    if (/Yearly$/.test(p.type)) return "yearly";
    return "custom";
  }
  function recurObj(kind, dueYmd) {
    if (!kind) return null;
    const start = dueYmd || todayYmd(), d = parseYmd(start);
    const P = {
      daily: { type: "daily", interval: 1 },
      weekdays: { type: "weekly", interval: 1, daysOfWeek: ["monday", "tuesday", "wednesday", "thursday", "friday"], firstDayOfWeek: "monday" },
      weekly: { type: "weekly", interval: 1, daysOfWeek: [DAYS[d.getDay()]], firstDayOfWeek: "monday" },
      monthly: { type: "absoluteMonthly", interval: 1, dayOfMonth: d.getDate() },
      yearly: { type: "absoluteYearly", interval: 1, dayOfMonth: d.getDate(), month: d.getMonth() + 1 }
    }[kind];
    return P ? { pattern: P, range: { type: "noEnd", startDate: start } } : null;
  }
  function columnOf(x) {
    const cols = S.settings.columns;
    if (isDone(x)) return cols.find((c) => c.status === "completed") || cols[cols.length - 1];
    const custom = cols.find((c) => c.kind === "category" && cats(x).includes(c.category));
    if (custom) return custom;
    if (x.status === "notStarted" || !x.status) return cols.find((c) => c.status === "notStarted") || cols[0];
    return cols.find((c) => c.status === "inProgress") || cols.find((c) => c.status === "notStarted") || cols[0];
  }
  function columnPatch(x, col) {
    const c = cats(x).filter((k) => !k.startsWith(BOARD_PREFIX));
    if (col.kind === "category") { c.push(col.category); return { categories: c, status: isDone(x) ? "notStarted" : x.status || "notStarted" }; }
    return { categories: c, status: col.status };
  }
  function bodyText(x) {
    if (!x.body || !x.body.content) return "";
    if (x.body.contentType === "html") { const d = document.createElement("div"); d.innerHTML = x.body.content; return d.textContent.trim(); }
    return x.body.content;
  }
  function emailLink(x) { const r = (x.linkedResources || []).find((k) => k.webUrl && k.applicationName !== PARENT_APP); return r ? r.webUrl : ""; }

  // Comments and the assigned person are kept at the end of the task's notes, below a separator line,
  // so they stay readable in To Do:   ──── Kanban ────  /  [@] Marta  /  [14.12.2026 15:12] text
  const SEP = "──── Kanban ────";
  function splitBody(x) {
    const txt = bodyText(x), i = txt.indexOf(SEP);
    const out = { notes: (i < 0 ? txt : txt.slice(0, i)).replace(/\s+$/, ""), comments: [], person: "" };
    if (i >= 0) txt.slice(i + SEP.length).split("\n").forEach((line) => {
      let m;
      if ((m = line.match(/^\[@\]\s*(.*)$/))) out.person = m[1].trim();
      else if ((m = line.match(/^\[(\d\d\.\d\d\.\d{4} \d\d:\d\d)\]\s?(.*)$/))) out.comments.push({ ts: m[1], text: m[2] });
    });
    return out;
  }
  function joinBody(p) {
    let s = p.notes || "";
    if (p.person || p.comments.length) {
      s += (s ? "\n\n" : "") + SEP;
      if (p.person) s += "\n[@] " + p.person;
      p.comments.forEach((c) => (s += "\n[" + c.ts + "] " + c.text.replace(/\s*\n\s*/g, " / ")));
    }
    return { content: s, contentType: "text" };
  }
  const personOf = (x) => splitBody(x).person;
  function stampFull() { const d = new Date(); return pad(d.getDate()) + "." + pad(d.getMonth() + 1) + "." + d.getFullYear() + " " + pad(d.getHours()) + ":" + pad(d.getMinutes()); }

  // Parent / sub-task links
  function parentLink(x) { return (x.linkedResources || []).find((r) => r.applicationName === PARENT_APP); }
  function parentOf(x) { const r = parentLink(x); return r ? S.tasks.find((k) => k.id === r.externalId && !cats(k).includes(MOVED)) : null; }
  function childrenOf(x) { return S.tasks.filter((k) => !cats(k).includes(MOVED) && (parentLink(k) || {}).externalId === x.id); }
  function isAncestor(a, x) { for (let p = parentOf(x), n = 0; p && n < 50; p = parentOf(p), n++) if (p.id === a.id) return true; return false; }
  function parentRes(p) { return { webUrl: location.origin + location.pathname + "#task=" + encodeURIComponent(p.id), applicationName: PARENT_APP, displayName: "↑ " + (p.title || ""), externalId: p.id }; }
  function listName(id) { const l = S.lists.find((k) => k.id === id); return l ? l.displayName : ""; }
  function writableList(id) { return S.lists.find((l) => l.id === id && l.wellknownListName !== "flaggedEmails"); }
  function defaultList() { return S.lists.find((l) => l.wellknownListName === "defaultList") || S.lists.find((l) => l.wellknownListName !== "flaggedEmails") || S.lists[0]; }
  function findTask(id) { return S.tasks.find((x) => x.id === id); }

  // ---------- Settings storage (roams with mailbox inside Outlook) ----------
  function loadSettings() {
    let s = null;
    try { if (S.inOutlook) s = Office.context.roamingSettings.get("kanbanSettings"); } catch (e) {}
    if (!s) try { s = JSON.parse(localStorage.getItem("kanbanSettings") || "null"); } catch (e) {}
    if (s && s.columns) S.settings = Object.assign(clone(DEFAULT_SETTINGS), s);
  }
  function saveSettings() {
    try { localStorage.setItem("kanbanSettings", JSON.stringify(S.settings)); } catch (e) {}
    try { if (S.inOutlook) { Office.context.roamingSettings.set("kanbanSettings", S.settings); Office.context.roamingSettings.saveAsync(); } } catch (e) {}
  }

  // ---------- Auth + Graph ----------
  let pca = null;
  async function initAuth() {
    const conf = {
      auth: { clientId: CFG.clientId, authority: CFG.authority || "https://login.microsoftonline.com/common", redirectUri: new URL("redirect.html", location.href).href },
      cache: { cacheLocation: "localStorage" }
    };
    pca = S.inOutlook && msal.createNestablePublicClientApplication
      ? await msal.createNestablePublicClientApplication(conf)
      : await msal.PublicClientApplication.createPublicClientApplication(conf);
  }
  async function getToken(interactive) {
    const account = pca.getActiveAccount() || pca.getAllAccounts()[0];
    try {
      const r = await pca.acquireTokenSilent({ scopes: SCOPES, account });
      if (r.account) pca.setActiveAccount(r.account);
      return r.accessToken;
    } catch (e) {
      if (!interactive) throw e;
      const r = await pca.acquireTokenPopup({ scopes: SCOPES });
      pca.setActiveAccount(r.account);
      return r.accessToken;
    }
  }
  async function g(path, opts = {}) {
    const token = await getToken(false);
    const url = path.startsWith("http") ? path : GRAPH + path;
    const json = opts.body && typeof opts.body === "object" && !(opts.body instanceof Blob);
    const headers = Object.assign({ Authorization: "Bearer " + token }, json ? { "Content-Type": "application/json" } : {}, opts.headers || {});
    const res = await fetch(url, { method: opts.method || "GET", headers, body: json ? JSON.stringify(opts.body) : opts.body });
    if (res.status === 204) return null;
    if (opts.raw) { if (!res.ok) throw new Error("Graph " + res.status); return res; }
    const data = await res.json().catch(() => null);
    if (!res.ok) throw new Error((data && data.error && data.error.message) || "Graph error " + res.status);
    return data;
  }
  async function gAll(path, maxPages = 10) {
    let out = [], next = path, n = 0;
    while (next && n++ < maxPages) { const d = await g(next); out = out.concat(d.value || []); next = d["@odata.nextLink"]; }
    return out;
  }

  const GraphAPI = {
    async me() { const m = await g("/me?$select=displayName,mail,userPrincipalName"); return m.displayName || m.mail || m.userPrincipalName; },
    async loadAll() {
      const lists = await gAll("/me/todo/lists");
      const cutoff = Date.now() - DONE_DAYS * 864e5;
      const failed = [];
      const per = await Promise.all(lists.map(async (l) => {
        let tasks;
        try { tasks = await gAll(`/me/todo/lists/${l.id}/tasks?$top=100&$expand=checklistItems,linkedResources`); }
        catch (e) {
          try { tasks = await gAll(`/me/todo/lists/${l.id}/tasks?$top=100`); }
          catch (e2) { console.error(l.displayName, e2); failed.push(l.displayName); return []; }
        }
        return tasks.filter((x) => !isDone(x) || !x.completedDateTime || new Date(x.completedDateTime.dateTime.replace(/\.\d+$/, "") + "Z").getTime() > cutoff)
          .map((x) => Object.assign(x, { listId: l.id }));
      }));
      return { lists, tasks: per.flat(), failed };
    },
    async create(listId, body) { const x = await g(`/me/todo/lists/${listId}/tasks`, { method: "POST", body }); x.listId = listId; return x; },
    async patch(x, body) { return g(`/me/todo/lists/${x.listId}/tasks/${x.id}`, { method: "PATCH", body }); },
    async remove(x) { return g(`/me/todo/lists/${x.listId}/tasks/${x.id}`, { method: "DELETE" }); },
    async attachments(x) { return (await g(`/me/todo/lists/${x.listId}/tasks/${x.id}/attachments`)).value || []; },
    async attachmentBlob(x, a) {
      const full = await g(`/me/todo/lists/${x.listId}/tasks/${x.id}/attachments/${a.id}`);
      const bin = atob(full.contentBytes); const arr = new Uint8Array(bin.length);
      for (let i = 0; i < bin.length; i++) arr[i] = bin.charCodeAt(i);
      return new Blob([arr], { type: full.contentType || "application/octet-stream" });
    },
    async addAttachment(x, file) {
      const base = `/me/todo/lists/${x.listId}/tasks/${x.id}/attachments`;
      if (file.size <= MAX_SIMPLE_UPLOAD) {
        return g(base, { method: "POST", body: { "@odata.type": "#microsoft.graph.taskFileAttachment", name: file.name, contentType: file.type || "application/octet-stream", contentBytes: await fileToBase64(file) } });
      }
      // Larger files (up to 25 MB): upload session in chunks
      const s = await g(base + "/createUploadSession", { method: "POST", body: { attachmentInfo: { attachmentType: "file", name: file.name, size: file.size } } });
      const CH = 10 * 320 * 1024;
      for (let start = 0; start < file.size; start += CH) {
        const end = Math.min(start + CH, file.size);
        const r = await fetch(s.uploadUrl, { method: "PUT", headers: { "Content-Type": "application/octet-stream", "Content-Range": `bytes ${start}-${end - 1}/${file.size}` }, body: file.slice(start, end) });
        if (!r.ok) throw new Error("Upload failed (" + r.status + ")");
      }
      return {};
    },
    async removeAttachment(x, a) { return g(`/me/todo/lists/${x.listId}/tasks/${x.id}/attachments/${a.id}`, { method: "DELETE" }); },
    async addStep(x, name, checked) { return g(`/me/todo/lists/${x.listId}/tasks/${x.id}/checklistItems`, { method: "POST", body: { displayName: name, isChecked: !!checked } }); },
    async patchStep(x, s, body) { return g(`/me/todo/lists/${x.listId}/tasks/${x.id}/checklistItems/${s.id}`, { method: "PATCH", body }); },
    async removeStep(x, s) { return g(`/me/todo/lists/${x.listId}/tasks/${x.id}/checklistItems/${s.id}`, { method: "DELETE" }); },
    async addLink(x, res) { return g(`/me/todo/lists/${x.listId}/tasks/${x.id}/linkedResources`, { method: "POST", body: res }); },
    async removeLink(x, r) { if (r.id) return g(`/me/todo/lists/${x.listId}/tasks/${x.id}/linkedResources/${r.id}`, { method: "DELETE" }); },
    // Uses only the email that is open in Outlook (Office.js, ReadItem permission) – no access to the rest of the mailbox.
    async taskFromCurrentEmail(listId) {
      const mb = Office.context.mailbox, item = mb.item;
      const call = (fn) => new Promise((res, rej) => fn((r) => (r.status === Office.AsyncResultStatus.Succeeded ? res(r.value) : rej(new Error(r.error && r.error.message || "Outlook error")))));
      const subject = item.subject || t("untitled");
      const from = item.from ? item.from.displayName || item.from.emailAddress : "";
      let preview = "";
      try { preview = (await call((cb) => item.body.getAsync(Office.CoercionType.Text, cb))).replace(/\s+\n/g, "\n").trim().slice(0, 600); } catch (e) {}
      let link = "";
      try {
        const host = (mb.userProfile && mb.userProfile.accountType === "msa") ? "https://outlook.live.com" : "https://outlook.office.com";
        link = host + "/owa/?ItemID=" + encodeURIComponent(item.itemId) + "&exvsurl=1&viewmodel=ReadMessageItem";
      } catch (e) {}
      const x = await this.create(listId, Object.assign({
        title: subject,
        body: { content: (from ? "From: " + from + "\n\n" : "") + preview, contentType: "text" }
      }, link ? { linkedResources: [{ webUrl: link, applicationName: "Outlook", displayName: subject }] } : {}));
      let copied = 0, skipped = 0;
      const atts = (item.attachments || []).filter((a) => a.attachmentType === "file" && !a.isInline);
      const canRead = Office.context.requirements.isSetSupported("Mailbox", "1.8") && item.getAttachmentContentAsync;
      for (const a of atts) {
        if (!canRead) { skipped++; continue; }
        try {
          const c = await call((cb) => item.getAttachmentContentAsync(a.id, cb));
          if (c.format !== "base64") { skipped++; continue; }
          const bin = atob(c.content), arr = new Uint8Array(bin.length);
          for (let i = 0; i < bin.length; i++) arr[i] = bin.charCodeAt(i);
          await this.addAttachment(x, new File([arr], a.name, { type: a.contentType || "application/octet-stream" }));
          copied++;
        } catch (e) { console.error(e); skipped++; }
      }
      x.hasAttachments = copied > 0;
      if (link && !(x.linkedResources || []).length) x.linkedResources = [{ webUrl: link, applicationName: "Outlook", displayName: subject }];
      return { task: x, copied, skipped };
    }
  };

  // ---------- Demo backend (sample data, in memory) ----------
  function demoData() {
    const td = todayYmd(), d = (n) => ymd(addDays(new Date(), n));
    const pl = LANG === "pl";
    const L = [
      { id: "L1", displayName: pl ? "Zadania" : "Tasks", wellknownListName: "defaultList" },
      { id: "L2", displayName: pl ? "Praca" : "Work", wellknownListName: "none" },
      { id: "L3", displayName: pl ? "Oflagowane wiadomości" : "Flagged email", wellknownListName: "flaggedEmails" }
    ];
    let n = 0;
    const T = (o) => Object.assign({ id: "T" + (++n), status: "notStarted", importance: "normal", categories: [], checklistItems: [], linkedResources: [], hasAttachments: false, body: { content: "", contentType: "text" } }, o);
    return {
      lists: L,
      tasks: [
        T({ listId: "L2", title: pl ? "Wysłać ofertę do Kowalski i S-ka" : "Send offer to Kowalski & Co", importance: "high", categories: [URGENT, pl ? "klient" : "client"], dueDateTime: dueObj(td), isReminderOn: true, reminderDateTime: reminderPatch(td, "15:00").reminderDateTime, hasAttachments: true, _atts: [{ id: "A1", name: "oferta.pdf", contentType: "application/pdf", size: 182000 }] }),
        T({ listId: "L3", title: pl ? "RE: Faktura 11/2026 – brak numeru zamówienia" : "RE: Invoice 11/2026 – missing PO number", categories: [URGENT], dueDateTime: dueObj(d(-1)), linkedResources: [{ webUrl: "https://outlook.live.com/mail/", displayName: "Email" }], hasAttachments: true, _atts: [{ id: "A2", name: "faktura-11-2026.pdf", contentType: "application/pdf", size: 96000 }] }),
        T({ listId: "L2", title: pl ? "Kalkulacja kosztów menu na Q1" : "Prepare Q1 menu costing", importance: "high", status: "inProgress", dueDateTime: dueObj(d(3)), checklistItems: [{ id: "C1", displayName: pl ? "Zebrać ceny dostawców" : "Collect supplier prices", isChecked: true }, { id: "C2", displayName: pl ? "Zaktualizować receptury" : "Update recipes sheet", isChecked: false }, { id: "C3", displayName: pl ? "Wysłać do kierownika" : "Send to manager", isChecked: false }] }),
        T({ listId: "L2", title: pl ? "Raport tygodniowy" : "Weekly report", importance: "high", categories: [pl ? "raport" : "report"], dueDateTime: dueObj(d(4)), recurrence: recurObj("weekly", d(4)) }),
        T({ listId: "L2", title: pl ? "Podpisana umowa od dostawcy" : "Signed contract from supplier", categories: [BOARD_PREFIX + (pl ? "Czeka na klienta" : "Waiting for client")], status: "inProgress", dueDateTime: dueObj(d(6)) }),
        T({ listId: "L1", title: pl ? "Umówić serwis auta" : "Book car service", dueDateTime: dueObj(d(9)) }),
        T({ listId: "L1", title: pl ? "Poprosić Martę o aktualizację cennika" : "Ask Marta to update the price list", categories: [URGENT] }),
        T({ listId: "L1", title: pl ? "Posprzątać folder Pobrane" : "Tidy up downloads folder" }),
        T({ id: "P1", listId: "L2", title: pl ? "Otwarcie nowego lokalu" : "New restaurant opening", importance: "high", status: "inProgress", dueDateTime: dueObj(d(20)), body: { content: (pl ? "Projekt otwarcia lokalu przy Rynku." : "Opening project.") + "\n\n" + SEP + "\n[@] " + (pl ? "Ja" : "Me") + "\n[14.12.2026 10:05] " + (pl ? "Inspekcja sanepidu potwierdzona na 18.12" : "Health inspection confirmed for 18 Dec"), contentType: "text" } }),
        T({ listId: "L2", title: pl ? "Zamówić wyposażenie kuchni" : "Order kitchen equipment", importance: "high", categories: [URGENT], dueDateTime: dueObj(d(2)), linkedResources: [{ applicationName: PARENT_APP, externalId: "P1", webUrl: "#", displayName: "↑" }], hasAttachments: true, _atts: [{ id: "A3", name: "oferta-wyposazenie.pdf", contentType: "application/pdf", size: 240000 }], body: { content: SEP + "\n[@] Marta\n[14.12.2026 09:40] " + (pl ? "Dwie oferty w załączniku, czekam na trzecią" : "Two quotes attached, waiting for a third"), contentType: "text" } }),
        T({ listId: "L2", title: pl ? "Ułożyć menu otwarcia" : "Plan opening menu", importance: "high", status: "inProgress", dueDateTime: dueObj(d(10)), linkedResources: [{ applicationName: PARENT_APP, externalId: "P1", webUrl: "#", displayName: "↑" }] }),
        T({ listId: "L2", title: pl ? "Rekrutacja kelnerów" : "Hire waiting staff", dueDateTime: dueObj(d(12)), linkedResources: [{ applicationName: PARENT_APP, externalId: "P1", webUrl: "#", displayName: "↑" }], body: { content: SEP + "\n[@] Piotr", contentType: "text" } }),
        T({ listId: "L2", title: pl ? "Telefon do księgowej w sprawie VAT" : "Call accountant about VAT", status: "completed", importance: "high", completedDateTime: { dateTime: new Date().toISOString().slice(0, 19), timeZone: "UTC" } })
      ]
    };
  }
  const DemoAPI = {
    _d: null,
    async me() { return "Demo"; },
    async loadAll() { this._d = this._d || demoData(); return { lists: this._d.lists, tasks: this._d.tasks }; },
    async create(listId, body) { const x = Object.assign({ id: "T" + Date.now() + Math.random(), listId, status: "notStarted", importance: "normal", categories: [], checklistItems: [], linkedResources: [], hasAttachments: false, _atts: [] }, clone(body)); this._d.tasks.push(x); return x; },
    async patch(x, body) { return Object.assign(x, clone(body)); },
    async remove(x) { this._d.tasks = this._d.tasks.filter((k) => k !== x); },
    async attachments(x) { return x._atts || []; },
    async attachmentBlob(x, a) { return a._blob || new Blob(["Demo attachment: " + a.name], { type: "text/plain" }); },
    async addAttachment(x, file) { (x._atts = x._atts || []).push({ id: "A" + Date.now() + Math.random(), name: file.name, contentType: file.type, size: file.size, _blob: file }); return {}; },
    async removeAttachment(x, a) { x._atts = (x._atts || []).filter((k) => k !== a); },
    async addStep(x, name, checked) { return { id: "C" + Date.now() + Math.random(), displayName: name, isChecked: !!checked }; },
    async patchStep(x, s, body) { return Object.assign({}, s, body); },
    async removeStep() {},
    async addLink(x, res) { return Object.assign({ id: "R" + Date.now() + Math.random() }, res); },
    async removeLink() {},
    async taskFromCurrentEmail() { throw new Error(t("t_outlook_only")); }
  };
  const API = DEMO ? DemoAPI : GraphAPI;

  // ---------- Mutations (optimistic) ----------
  async function patchTask(x, patch, quiet) {
    const before = clone(Object.fromEntries(Object.keys(patch).map((k) => [k, x[k] === undefined ? null : x[k]])));
    Object.assign(x, patch); render(); if (!quiet) refreshDrawer();
    try { const r = await API.patch(x, patch); if (r && r.id) Object.assign(x, r, { listId: x.listId }); render(); if (!quiet) refreshDrawer(); }
    catch (e) { Object.assign(x, before); render(); refreshDrawer(); fail(e); }
  }
  async function setQuad(x, q) {
    if (quadOf(x) === q) return;
    const m = quadLists();
    if (m && m[q] && writableList(m[q])) {
      const copy = await moveTask(x, m[q]);
      if (copy && S.openId === x.id) openDrawer(copy.id);
      return;
    }
    await patchTask(x, quadPatch(x, q));
  }
  async function toggleImportant(x) { await patchTask(x, { importance: x.importance === "high" ? "normal" : "high" }); }
  async function moveToColumn(x, col) { if (columnOf(x).id !== col.id) await patchTask(x, columnPatch(x, col)); }
  async function toggleDone(x) {
    if (isDone(x)) return patchTask(x, { status: "notStarted" });
    await patchTask(x, { status: "completed" });
    toast(x.recurrence ? t("t_done_recur") : t("t_done"));
  }
  // Move = copy everything to the target list, then mark the original completed with a note (nothing is deleted)
  async function moveTask(x, targetListId) {
    if (!targetListId || targetListId === x.listId) return null;
    const target = listName(targetListId);
    toast(t("t_moving", { list: target }), 60000);
    try {
      const body = { title: x.title, importance: x.importance || "normal", categories: cats(x).slice(), status: x.status || "notStarted" };
      if (x.body && x.body.content) body.body = { content: bodyText(x), contentType: "text" };
      if (x.dueDateTime) body.dueDateTime = x.dueDateTime;
      if (x.isReminderOn && x.reminderDateTime) Object.assign(body, { isReminderOn: true, reminderDateTime: x.reminderDateTime });
      if (x.recurrence) body.recurrence = x.recurrence;
      const links = (x.linkedResources || []).filter((r) => r.webUrl).map((r) => Object.assign({ webUrl: r.webUrl, applicationName: r.applicationName || "Outlook", displayName: r.displayName || x.title }, r.externalId ? { externalId: r.externalId } : {}));
      if (links.length) body.linkedResources = links;
      const copy = await API.create(targetListId, body);
      copy.listId = targetListId;
      copy.checklistItems = [];
      for (const st of x.checklistItems || []) copy.checklistItems.push(await API.addStep(copy, st.displayName, st.isChecked));
      const atts = x.hasAttachments || x._atts ? await API.attachments(x) : [];
      for (const a of atts) await API.addAttachment(copy, new File([await API.attachmentBlob(x, a)], a.name, { type: a.contentType || "" }));
      copy.hasAttachments = atts.length > 0;
      if (!copy.linkedResources && links.length) copy.linkedResources = links;
      // Original: stop repeating first (so To Do doesn't spawn a new occurrence), then complete it with a note
      if (x.recurrence) await API.patch(x, { recurrence: null });
      const note = (bodyText(x) ? bodyText(x) + "\n\n" : "") + t("moved_note", { list: target });
      const oldPatch = { status: "completed", categories: cats(x).filter((c) => c !== MOVED).concat(MOVED), body: { content: note, contentType: "text" } };
      const r = await API.patch(x, oldPatch); Object.assign(x, oldPatch, { recurrence: null }, r && r.id ? r : {}, { listId: x.listId });
      if (!S.tasks.includes(copy)) S.tasks.push(copy);
      for (const k of childrenOf(x)) if (k !== copy) await setParent(k, copy, true);
      render(); toast(t("t_moved", { list: target }));
      return copy;
    } catch (e) { fail(e); return null; }
  }
  async function setParent(x, p, quiet) {
    try {
      const old = parentLink(x);
      if (old) { await API.removeLink(x, old); x.linkedResources = (x.linkedResources || []).filter((r) => r !== old); }
      if (p) { const r = await API.addLink(x, parentRes(p)); x.linkedResources = (x.linkedResources || []).concat(r && r.id ? r : parentRes(p)); }
      if (!quiet) { render(); refreshDrawer(); }
    } catch (e) { fail(e); }
  }
  function patchParts(x, fn) { const p = splitBody(x); fn(p); return patchTask(x, { body: joinBody(p) }); }
  async function stepToChild(x, st) {
    const child = await createFromQuick(st.displayName, { parent: x, listId: x.listId, done: st.isChecked });
    if (!child) return;
    try { await API.removeStep(x, st); x.checklistItems = (x.checklistItems || []).filter((k) => k !== st); } catch (e) { fail(e); }
    render(); refreshDrawer(); toast(t("t_step_to_child"));
  }
  async function deleteTask(x) {
    if (!confirm(t("c_delete_task", { name: x.title }))) return;
    try { await API.remove(x); S.tasks = S.tasks.filter((k) => k !== x); closeDrawer(); render(); toast(t("t_deleted")); } catch (e) { fail(e); }
  }

  // ---------- Quick add parser (Todoist-like, EN + PL) ----------
  function nextWeekday(target) { const d = new Date(); return addDays(d, (target - d.getDay() + 7) % 7); }
  const DAY_WORDS = [
    [0, "sun|sunday|niedz|niedziela|niedzielę|niedziele"],
    [1, "mon|monday|pon|poniedziałek|poniedzialek"],
    [2, "tue|tues|tuesday|wt|wtorek"],
    [3, "wed|wednesday|śr|sr|środa|środę|sroda|srode"],
    [4, "thu|thurs|thursday|czw|czwartek"],
    [5, "fri|friday|pt|pią|piątek|piatek"],
    [6, "sat|saturday|sob|sobota|sobotę|sobote"]
  ];
  function parseQuick(text) {
    let s = " " + text + " ";
    const out = { title: "", due: "", time: "", quad: 0, list: "", labels: [], repeat: "" };
    const take = (re, fn) => { s = s.replace(re, (...m) => { fn(...m); return " "; }); };
    const B = "(?=\\s)";
    const R = (src, flags = "i") => new RegExp("\\s" + src + B, flags);
    take(R("(?:!|p)([1-4])"), (_, n) => (out.quad = +n));
    take(R("!(urgent|important|pilne|ważne|wazne)", "gi"), (_, w) => {
      const u = /^(urgent|pilne)$/i.test(w);
      out.quad = !out.quad || out.quad === 4 ? (u ? 3 : 2) : (out.quad === 2 && u) || (out.quad === 3 && !u) ? 1 : out.quad;
    });
    take(/\s#([^\s]+)(?=\s)/, (_, n) => (out.list = n.replace(/_/g, " ")));
    take(/\s@([^\s]+)(?=\s)/g, (_, n) => out.labels.push(n.replace(/_/g, " ")));
    take(R("(every weekday|every workday|w dni robocze|dni robocze)"), () => (out.repeat = "weekdays"));
    take(R("(every day|daily|codziennie|co dzień|co dzien)"), () => (out.repeat = "daily"));
    take(R("(every week|weekly|co tydzień|co tydzien|co tydz)"), () => (out.repeat = "weekly"));
    take(R("(every month|monthly|co miesiąc|co miesiac|co mies)"), () => (out.repeat = "monthly"));
    take(R("(every year|yearly|co rok|co roku)"), () => (out.repeat = "yearly"));
    take(R("(?:at\\s|o\\s|godz\\.?\\s)?([01]?\\d|2[0-3]):([0-5]\\d)"), (_, h, m) => (out.time = pad(h) + ":" + m));
    take(R("(?:at\\s)?(1[0-2]|0?[1-9])\\s?(am|pm)"), (_, h, ap) => (out.time = pad((+h % 12) + (ap.toLowerCase() === "pm" ? 12 : 0)) + ":00"));
    take(R("(today|tod|dziś|dzis|dzisiaj)"), () => (out.due = todayYmd()));
    take(R("(day after tomorrow|pojutrze)"), () => (out.due = ymd(addDays(new Date(), 2))));
    take(R("(tomorrow|tmr|tom|jutro)"), () => (out.due = ymd(addDays(new Date(), 1))));
    take(R("(next week|w przyszłym tygodniu|w przyszlym tygodniu|przyszły tydzień|przyszly tydzien)"), () => (out.due = ymd(addDays(nextWeekday(1), new Date().getDay() === 1 ? 7 : 0))));
    take(R("(?:in|za)\\s(\\d{1,3})\\s(days?|dni|dzień|dzien|weeks?|tydzień|tydzien|tygodnie|tygodni)"), (_, n, u) => (out.due = ymd(addDays(new Date(), +n * (/^(w|t)/i.test(u) ? 7 : 1)))));
    take(/\s(\d{4})-(\d{2})-(\d{2})(?=\s)/, (_, y, m, d) => (out.due = `${y}-${m}-${d}`));
    take(/\s(\d{1,2})[./](\d{1,2})(?:[./](\d{2,4}))?(?=\s)/, (_, d, m, y) => {
      const now = new Date(); const yr = y ? (+y < 100 ? 2000 + +y : +y) : now.getFullYear();
      let dt = new Date(yr, +m - 1, +d); if (!y && dt < parseYmd(todayYmd())) dt = new Date(yr + 1, +m - 1, +d);
      out.due = ymd(dt);
    });
    for (const [idx, words] of DAY_WORDS) take(R("(?:on\\s|w\\s|we\\s)?(" + words + ")"), () => (out.due = ymd(nextWeekday(idx))));
    out.title = s.replace(/\s+/g, " ").trim();
    if ((out.time || out.repeat) && !out.due) out.due = todayYmd();
    return out;
  }
  function matchList(name) {
    if (!name) return null; const n = name.toLowerCase();
    const ok = S.lists.filter((l) => l.wellknownListName !== "flaggedEmails");
    return ok.find((l) => l.displayName.toLowerCase() === n) || ok.find((l) => l.displayName.toLowerCase().startsWith(n));
  }
  function prettyDate(y) {
    if (!y) return "";
    const td = todayYmd(); if (y === td) return t("today");
    if (y === ymd(addDays(new Date(), 1))) return t("tomorrow");
    if (y === ymd(addDays(new Date(), -1))) return t("yesterday");
    const d = parseYmd(y), diff = (d - parseYmd(td)) / 864e5;
    if (diff > 0 && diff < 7) { const w = d.toLocaleDateString(LOCALE(), { weekday: "long" }); return w.charAt(0).toUpperCase() + w.slice(1); }
    return d.toLocaleDateString(LOCALE(), { day: "numeric", month: "short", year: d.getFullYear() !== new Date().getFullYear() ? "numeric" : undefined });
  }
  function chipsFor(p) {
    const c = [];
    if (p.due) c.push(el("span", { class: "chip" }, "📅 " + prettyDate(p.due) + (p.time ? " " + p.time : "")));
    if (p.repeat) c.push(el("span", { class: "chip" }, "🔁 " + t("rec_" + p.repeat)));
    if (p.quad) c.push(el("span", { class: "chip q" + p.quad }, "● " + quadName(p.quad)));
    if (p.list) { const l = matchList(p.list); c.push(el("span", { class: "chip" }, "# " + (l ? l.displayName : p.list + " (" + t("not_found") + ")"))); }
    p.labels.forEach((l) => c.push(el("span", { class: "chip label" }, "@" + l)));
    return c;
  }
  async function createFromQuick(text, opts = {}) {
    const p = parseQuick(text);
    if (!p.title) { toast(t("t_type_name")); return null; }
    const wantQ = opts.quad || p.quad || 0, qm = quadLists();
    const qList = !p.list && !opts.listId && wantQ && qm && qm[wantQ] ? writableList(qm[wantQ]) : null;
    const list = matchList(p.list) || (opts.listId && writableList(opts.listId)) || qList || (S.listFilter && writableList(S.listFilter)) || defaultList();
    if (!list) { toast(t("t_no_list")); return null; }
    const col = opts.column || S.settings.columns.find((c) => c.status === "notStarted") || S.settings.columns[0];
    const draft = { categories: [], importance: "normal", status: "notStarted" };
    if (!quadOfList(list.id)) Object.assign(draft, quadPatch(draft, wantQ || 4));
    draft.categories = draft.categories.concat(p.labels);
    Object.assign(draft, columnPatch(draft, col));
    const body = { title: p.title, importance: draft.importance, categories: draft.categories, status: draft.status };
    if (p.due) body.dueDateTime = dueObj(p.due);
    if (p.time) Object.assign(body, reminderPatch(p.due, p.time));
    if (p.repeat) body.recurrence = recurObj(p.repeat, p.due);
    if (opts.parent) body.linkedResources = [parentRes(opts.parent)];
    if (opts.done) body.status = "completed";
    try {
      const x = await API.create(list.id, body); x.listId = list.id;
      if (body.linkedResources && !(x.linkedResources || []).length) x.linkedResources = body.linkedResources;
      if (!S.tasks.includes(x)) S.tasks.push(x); render(); return x;
    }
    catch (e) { fail(e); return null; }
  }

  // ---------- Filtering & sorting ----------
  function visibleTasks() {
    const q = S.search.toLowerCase();
    return S.tasks.filter((x) => !cats(x).includes(MOVED) &&
      (!S.listFilter || x.listId === S.listFilter) &&
      (!S.labelFilter || (S.labelFilter.startsWith("p:") ? personOf(x) === S.labelFilter.slice(2) : labelsOf(x).includes(S.labelFilter))) &&
      (!S.settings.hideChildren || S.view === "today" || S.view === "upcoming" || !parentOf(x)) &&
      (!q || (x.title || "").toLowerCase().includes(q) || bodyText(x).toLowerCase().includes(q) || labelsOf(x).some((l) => l.toLowerCase().includes(q))));
  }
  function sortTasks(a, b) { return quadOf(a) - quadOf(b) || (dueOf(a) || "9999").localeCompare(dueOf(b) || "9999") || (a.title || "").localeCompare(b.title || ""); }

  // ---------- Menus ----------
  function closeMenus() { document.querySelectorAll(".menu").forEach((m) => m.remove()); }
  function showMenu(x, y, items) {
    closeMenus();
    const m = el("div", { class: "menu" });
    items.forEach((it) => m.append(it === "-" ? el("div", { class: "sep" }) : el("div", { onclick: (e) => { e.stopPropagation(); closeMenus(); it.fn(); } }, it.label)));
    document.body.append(m);
    const r = m.getBoundingClientRect();
    m.style.left = Math.max(4, Math.min(x, innerWidth - r.width - 4)) + "px";
    m.style.top = Math.max(4, Math.min(y, innerHeight - r.height - 4)) + "px";
  }
  const QDOT = { 1: "🔴", 2: "🔵", 3: "🟠", 4: "⚪" };
  function quadMenu(x, px, py) {
    showMenu(px, py, [1, 2, 3, 4].map((q) => ({ label: (quadOf(x) === q ? "✓ " : "    ") + QDOT[q] + " " + quadName(q) + "  ·  " + t("qd" + q), fn: () => setQuad(x, q) })));
  }
  function taskMenu(x, px, py) {
    showMenu(px, py, [
      { label: t("open"), fn: () => openDrawer(x.id) },
      { label: isDone(x) ? t("not_done") : t("complete"), fn: () => toggleDone(x) },
      "-",
      ...S.settings.columns.filter((c) => c.id !== columnOf(x).id).map((c) => ({ label: "→ " + colName(c), fn: () => moveToColumn(x, c) })),
      "-",
      ...[1, 2, 3, 4].filter((q) => q !== quadOf(x)).map((q) => ({ label: QDOT[q] + " " + quadName(q), fn: () => setQuad(x, q) })),
      "-",
      ...S.lists.filter((l) => l.id !== x.listId && l.wellknownListName !== "flaggedEmails").map((l) => ({ label: "📁 " + t("move_to") + " " + l.displayName, fn: () => moveTask(x, l.id).then((c) => c && S.openId === x.id && openDrawer(c.id)) })),
      "-",
      { label: t("due_today"), fn: () => patchTask(x, { dueDateTime: dueObj(todayYmd()) }) },
      { label: t("due_tomorrow"), fn: () => patchTask(x, { dueDateTime: dueObj(ymd(addDays(new Date(), 1))) }) },
      "-",
      { label: "🗑 " + t("delete"), fn: () => deleteTask(x) }
    ]);
  }

  // ---------- Card / row ----------
  function metaBits(x) {
    const bits = [];
    const due = dueOf(x);
    if (due) bits.push(el("span", { class: !isDone(x) && due < todayYmd() ? "overdue" : due === todayYmd() ? "today" : null }, "📅 " + prettyDate(due)));
    const rem = reminderOf(x); if (rem) bits.push(el("span", null, "⏰ " + rem));
    const rc = recurOf(x); if (rc) bits.push(el("span", { title: t("rec_" + rc) }, "🔁"));
    const steps = x.checklistItems || []; if (steps.length) bits.push(el("span", null, "☑ " + steps.filter((s) => s.isChecked).length + "/" + steps.length));
    if (S.view !== "board") { const col = columnOf(x); bits.push(el("span", { class: "chip status", style: "--c:" + col.color, title: t("column") }, colName(col))); }
    const kids = childrenOf(x); if (kids.length) bits.push(el("span", { title: t("subtasks") }, "⊞ " + kids.filter(isDone).length + "/" + kids.length));
    const parts = splitBody(x);
    if (parts.person) bits.push(el("span", null, "👤 " + parts.person));
    if (parts.comments.length) bits.push(el("span", { title: t("comments") }, "💬 " + parts.comments.length));
    if (x.hasAttachments) bits.push(el("span", { title: t("has_atts") }, "📎"));
    if (emailLink(x)) bits.push(el("span", { title: t("linked_email") }, "✉"));
    if (!S.listFilter) bits.push(el("span", null, listName(x.listId)));
    labelsOf(x).forEach((l) => bits.push(el("span", { class: "chip label" }, "@" + l)));
    return bits;
  }
  function prioBadge(x) {
    const q = quadOf(x);
    return el("button", { class: "prio q" + q, title: t("change_prio"), onclick: (e) => { e.stopPropagation(); const r = e.currentTarget.getBoundingClientRect(); quadMenu(x, r.left, r.bottom + 2); } }, quadName(q));
  }
  function checkBtn(x) {
    return el("button", { class: "check" + (isDone(x) ? " on" : ""), title: isDone(x) ? t("not_done") : t("complete"), onclick: (e) => { e.stopPropagation(); toggleDone(x); } }, "✓");
  }
  function starBtn(x) {
    const on = x.importance === "high";
    return el("button", { class: "star" + (on ? " on" : ""), title: t("important"), onclick: (e) => { e.stopPropagation(); toggleImportant(x); } }, on ? "★" : "☆");
  }
  function moreBtn(x) { return el("button", { class: "more", onclick: (e) => { e.stopPropagation(); taskMenu(x, e.clientX, e.clientY); } }, "⋯"); }
  const hasFiles = (e) => e.dataTransfer && Array.from(e.dataTransfer.types || []).includes("Files");
  function taskEl(x, cls) {
    const q = quadOf(x), par = parentOf(x);
    const c = el("div", { class: cls + " q" + q + (isDone(x) ? " done" : ""), "data-id": x.id },
      par ? el("div", { class: "parent-tag" }, "↳ " + (par.title || "")) : null,
      el("div", { class: "top" }, checkBtn(x), el("div", { class: "t" }, x.title || t("untitled")), moreBtn(x), starBtn(x)),
      el("div", { class: "meta" }, prioBadge(x), metaBits(x)));
    c.addEventListener("click", () => openDrawer(x.id));
    c.addEventListener("contextmenu", (e) => { e.preventDefault(); taskMenu(x, e.clientX, e.clientY); });
    // drop files from desktop / Outlook onto a task to attach them
    c.addEventListener("dragover", (e) => { if (hasFiles(e)) { e.preventDefault(); e.stopPropagation(); c.classList.add("file-over"); } });
    c.addEventListener("dragleave", () => c.classList.remove("file-over"));
    c.addEventListener("drop", (e) => { if (hasFiles(e)) { e.preventDefault(); e.stopPropagation(); c.classList.remove("file-over"); attachFiles(x, e.dataTransfer.files); } });
    return c;
  }
  function cardEl(x) {
    const c = taskEl(x, "card");
    c.draggable = true;
    c.addEventListener("dragstart", (e) => { e.dataTransfer.setData("text/task-id", x.id); e.dataTransfer.effectAllowed = "move"; c.classList.add("dragging"); });
    c.addEventListener("dragend", () => c.classList.remove("dragging"));
    return c;
  }
  function dropTarget(node, onTask) {
    node.addEventListener("dragover", (e) => { if (!hasFiles(e)) { e.preventDefault(); node.classList.add("drag-over"); } });
    node.addEventListener("dragleave", (e) => { if (!node.contains(e.relatedTarget)) node.classList.remove("drag-over"); });
    node.addEventListener("drop", (e) => {
      node.classList.remove("drag-over");
      const id = e.dataTransfer.getData("text/task-id"); const x = id && findTask(id);
      if (x) { e.preventDefault(); onTask(x); }
    });
  }
  function quickColumnAdd(container, opts) {
    const btn = el("button", { class: "col-add" }, t("add_task"));
    btn.onclick = () => {
      const inp = el("input", { placeholder: t("col_quick_ph") });
      const f = el("form", { class: "quick" }, inp, el("button", { class: "primary", type: "submit" }, t("add")));
      f.onsubmit = async (e) => { e.preventDefault(); const v = inp.value; inp.value = ""; if (v.trim()) await createFromQuick(v, opts); };
      inp.addEventListener("keydown", (e) => { if (e.key === "Escape") f.replaceWith(btn); });
      btn.replaceWith(f); inp.focus();
    };
    container.append(btn);
  }

  // ---------- Views ----------
  function render() {
    const v = S.view;
    $("board").classList.toggle("hidden", v !== "board");
    $("matrix").classList.toggle("hidden", v !== "matrix");
    $("listView").classList.toggle("hidden", v !== "today" && v !== "upcoming");
    document.querySelectorAll("#tabs button").forEach((b) => b.classList.toggle("active", b.dataset.view === v));
    $("viewTitle").textContent = t("v_" + v);
    $("viewSub").textContent = v === "today" ? new Date().toLocaleDateString(LOCALE(), { weekday: "long", day: "numeric", month: "long" }) : t("sub_" + v);
    renderFilters();
    if (v === "board") renderBoard();
    else if (v === "matrix") renderMatrix();
    else renderList(v);
  }
  function renderFilters() {
    fillSelect($("listFilter"), [["", t("all_lists")], ...S.lists.map((l) => [l.id, l.displayName])], S.listFilter);
    const labels = [...new Set(S.tasks.flatMap(labelsOf))].sort();
    const people = [...new Set(S.tasks.map(personOf).filter(Boolean))].sort();
    const opts = [["", t("all_labels")], ...labels.map((l) => [l, "@" + l]), ...people.map((n) => ["p:" + n, "👤 " + n])];
    if (!opts.some((o) => o[0] === S.labelFilter)) S.labelFilter = "";
    fillSelect($("labelFilter"), opts, S.labelFilter);
    $("dPeople").replaceChildren(...people.map((n) => el("option", { value: n })));
  }
  function renderBoard() {
    const tasks = visibleTasks();
    $("board").replaceChildren(...S.settings.columns.map((col) => {
      const mine = tasks.filter((x) => columnOf(x).id === col.id).sort(sortTasks);
      const node = el("section", { class: "col", style: "--colc:" + col.color },
        el("div", { class: "col-head" }, el("span", { class: "dot" }), el("strong", null, colName(col)), el("span", { class: "count" }, mine.length)),
        el("div", { class: "col-body" }, mine.map(cardEl)));
      if (col.status !== "completed") quickColumnAdd(node, { column: col });
      dropTarget(node, (x) => moveToColumn(x, col));
      return node;
    }));
  }
  function renderMatrix() {
    const tasks = visibleTasks().filter((x) => !isDone(x));
    const quad = (q) => {
      const mine = tasks.filter((x) => quadOf(x) === q).sort(sortTasks);
      const node = el("section", { class: "quad q" + q },
        el("div", { class: "col-head" }, el("strong", null, quadName(q)), el("span", { class: "sub" }, t("qd" + q)), el("span", { class: "spacer" }), el("span", { class: "count" }, mine.length)),
        el("div", { class: "col-body" }, mine.map(cardEl)));
      quickColumnAdd(node, { quad: q });
      dropTarget(node, (x) => setQuad(x, q));
      return node;
    };
    $("matrix").replaceChildren(el("div", { class: "axis" }, t("urgent")), el("div", { class: "axis" }, t("not_urgent")), quad(1), quad(2), quad(3), quad(4));
  }
  function renderList(kind) {
    const td = todayYmd();
    const tasks = visibleTasks().filter((x) => !isDone(x));
    const out = [];
    const sec = (title, items, cls) => { if (items.length) out.push(el("h3", { class: cls }, title, el("span", { class: "muted small" }, items.length)), ...items.sort(sortTasks).map((x) => taskEl(x, "lrow"))); };
    sec(t("overdue"), tasks.filter((x) => dueOf(x) && dueOf(x) < td), "overdue");
    if (kind === "today") {
      sec(t("today"), tasks.filter((x) => dueOf(x) === td));
      sec(quadName(1) + " – " + t("no_date_q1"), tasks.filter((x) => !dueOf(x) && quadOf(x) === 1));
      if (!out.length) out.push(el("div", { class: "empty" }, t("nothing_today")));
    } else {
      for (let i = 0; i < 14; i++) {
        const d = ymd(addDays(new Date(), i));
        sec(prettyDate(d) + (i < 2 ? " · " + parseYmd(d).toLocaleDateString(LOCALE(), { day: "numeric", month: "short" }) : ""), tasks.filter((x) => dueOf(x) === d));
      }
      sec(t("later"), tasks.filter((x) => dueOf(x) > ymd(addDays(new Date(), 13))));
      sec(t("no_date"), tasks.filter((x) => !dueOf(x)));
      if (!out.length) out.push(el("div", { class: "empty" }, t("no_tasks")));
    }
    $("listView").replaceChildren(...out);
  }

  // ---------- Drawer ----------
  function openDrawer(id) { S.openId = id; $("drawer").classList.remove("hidden"); refreshDrawer(true); }
  function closeDrawer() { S.openId = null; $("drawer").classList.add("hidden"); }
  function refreshDrawer(loadAtts) {
    const x = S.openId && findTask(S.openId); if (!x) return;
    const focused = document.activeElement;
    if (focused !== $("dTitle")) $("dTitle").value = x.title || "";
    const parts = splitBody(x);
    if (focused !== $("dNotes")) $("dNotes").value = parts.notes;
    if (focused !== $("dPerson")) $("dPerson").value = parts.person;
    const par = parentOf(x);
    $("dParentRow").replaceChildren(...(par ? [el("a", { onclick: () => openDrawer(par.id) }, "↑ " + (par.title || t("untitled")))] : []));
    const cands = S.tasks.filter((k) => k !== x && !isDone(k) && !cats(k).includes(MOVED) && !isAncestor(x, k)).sort((a, b) => (a.title || "").localeCompare(b.title || ""));
    fillSelect($("dParent"), [["", t("no_parent")], ...cands.map((k) => [k.id, k.title || t("untitled")])], par ? par.id : "");
    renderChildren(x); renderComments(x, parts);
    if (focused !== $("dLabels")) $("dLabels").value = labelsOf(x).join(", ");
    $("dCheck").className = "check" + (isDone(x) ? " on" : "");
    $("dStar").className = "star" + (x.importance === "high" ? " on" : ""); $("dStar").textContent = x.importance === "high" ? "★" : "☆";
    fillSelect($("dColumn"), S.settings.columns.map((c) => [c.id, colName(c)]), columnOf(x).id);
    fillSelect($("dPriority"), [1, 2, 3, 4].map((q) => [q, QDOT[q] + " " + quadName(q)]), quadOf(x));
    fillSelect($("dList"), S.lists.filter((l) => l.id === x.listId || l.wellknownListName !== "flaggedEmails").map((l) => [l.id, l.displayName]), x.listId);
    $("dList").disabled = cats(x).includes(MOVED);
    $("dDue").value = dueOf(x); $("dReminder").value = reminderOf(x);
    $("dRepeat").value = recurOf(x) === "custom" ? "" : recurOf(x);
    const link = emailLink(x); $("dEmail").classList.toggle("hidden", !link); if (link) $("dEmail").href = link;
    renderSteps(x);
    if (loadAtts) loadAttachments(x);
  }
  function renderSteps(x) {
    const steps = x.checklistItems || [];
    $("dSubs").replaceChildren(...steps.map((s) => el("li", { class: s.isChecked ? "done" : null },
      el("button", { class: "check" + (s.isChecked ? " on" : ""), onclick: async () => {
        const was = s.isChecked; s.isChecked = !was; renderSteps(x); render();
        try { await API.patchStep(x, s, { isChecked: s.isChecked }); } catch (e) { s.isChecked = was; renderSteps(x); fail(e); }
      } }, "✓"),
      el("span", null, s.displayName),
      el("button", { class: "x", title: t("to_subtask"), onclick: () => stepToChild(x, s) }, "↗"),
      el("button", { class: "x", title: t("remove"), onclick: async () => {
        try { await API.removeStep(x, s); x.checklistItems = steps.filter((k) => k !== s); renderSteps(x); render(); } catch (e) { fail(e); }
      } }, "✕"))));
  }
  function renderChildren(x) {
    const kids = childrenOf(x).sort((a, b) => isDone(a) - isDone(b) || sortTasks(a, b));
    $("dChildCount").textContent = kids.length ? kids.filter(isDone).length + "/" + kids.length : "";
    $("dChildren").replaceChildren(...kids.map((k) => {
      const due = dueOf(k), who = personOf(k);
      return el("li", { class: isDone(k) ? "done" : null, onclick: () => openDrawer(k.id) },
        el("button", { class: "check" + (isDone(k) ? " on" : ""), onclick: (e) => { e.stopPropagation(); toggleDone(k); } }, "✓"),
        el("span", { class: "kid-t" }, k.title || t("untitled")),
        el("span", { class: "kid-meta" }, prioBadge(k), due ? el("span", { class: !isDone(k) && due < todayYmd() ? "overdue" : null }, "📅 " + prettyDate(due)) : null, who ? el("span", null, "👤 " + who) : null, k.hasAttachments ? "📎" : null));
    }));
  }
  function renderComments(x, parts) {
    $("dComments").replaceChildren(...parts.comments.map((c, i) => el("li", null,
      el("div", { class: "c-head" }, el("span", { class: "muted small" }, c.ts), el("span", { class: "spacer" }),
        el("button", { class: "x", title: t("remove"), onclick: () => patchParts(x, (p) => p.comments.splice(i, 1)) }, "✕")),
      el("div", null, c.text))));
  }
  async function loadAttachments(x) {
    const ul = $("dAtts"); ul.replaceChildren(el("li", { class: "muted" }, t("loading")));
    try {
      const atts = await API.attachments(x);
      x.hasAttachments = atts.length > 0;
      if (S.openId !== x.id) return;
      ul.replaceChildren(...(atts.length ? atts.map((a) => attRow(x, a)) : [el("li", { class: "muted small", style: "border:none" }, t("no_atts"))]));
    } catch (e) { ul.replaceChildren(); fail(e); }
  }
  function attRow(x, a) {
    const isImg = /^image\//.test(a.contentType || "");
    const thumb = isImg ? el("img", { alt: a.name }) : el("div", { class: "ico" }, (a.name.split(".").pop() || "file").slice(0, 4).toUpperCase());
    if (isImg) API.attachmentBlob(x, a).then((b) => { thumb.src = URL.createObjectURL(b); thumb.onclick = () => lightbox(thumb.src); }).catch(() => {});
    const download = async () => { try { const b = await API.attachmentBlob(x, a); const u = URL.createObjectURL(b); const l = el("a", { href: u, download: a.name }); document.body.append(l); l.click(); l.remove(); } catch (e) { fail(e); } };
    return el("li", null, thumb,
      el("div", { class: "name", title: a.name }, a.name, el("div", { class: "muted small" }, a.size ? Math.round(a.size / 1024) + " KB" : "")),
      el("a", { onclick: download }, t("download")),
      el("button", { class: "icon", title: t("remove"), onclick: async () => { if (!confirm(t("c_remove_att", { name: a.name }))) return; try { await API.removeAttachment(x, a); loadAttachments(x); render(); } catch (e) { fail(e); } } }, "🗑"));
  }
  function lightbox(src) { const lb = el("div", { class: "lightbox", onclick: () => lb.remove() }, el("img", { src })); document.body.append(lb); }
  async function attachFiles(x, files) {
    files = Array.from(files || []); if (!files.length) return;
    toast(t("t_attaching", { n: files.length }), 60000);
    try {
      for (const f of files) { if (f.size > 25 * 1024 * 1024) { toast(t("t_too_big", { name: f.name }), 4000); continue; } await API.addAttachment(x, f); }
      x.hasAttachments = true; render(); toast(t("t_attached"));
      if (S.openId === x.id) loadAttachments(x);
    } catch (e) { fail(e); }
  }

  // ---------- Settings modal ----------
  function renderSettings() {
    document.querySelectorAll("#segTheme button").forEach((b) => b.classList.toggle("on", b.dataset.val === (S.settings.theme || "auto")));
    document.querySelectorAll("#segLang button").forEach((b) => b.classList.toggle("on", b.dataset.val === (S.settings.lang || "auto")));
    const cols = S.settings.columns;
    $("colList").replaceChildren(...cols.map((c, i) => {
      const name = el("input", { type: "text", value: colName(c) });
      name.onchange = () => renameColumn(c, name.value.trim());
      const color = el("input", { type: "color", value: c.color });
      color.onchange = () => { c.color = color.value; saveSettings(); render(); };
      const move = (d) => { cols.splice(i + d, 0, cols.splice(i, 1)[0]); saveSettings(); renderSettings(); render(); };
      return el("li", null,
        el("span", { class: "lock" }, c.kind === "status" ? t("st_status") : t("st_custom")), name, color,
        el("button", { class: "icon", title: t("move_up"), disabled: i === 0, onclick: () => move(-1) }, "↑"),
        el("button", { class: "icon", title: t("move_down"), disabled: i === cols.length - 1, onclick: () => move(1) }, "↓"),
        c.kind === "category" ? el("button", { class: "icon", title: t("del_col"), onclick: () => deleteColumn(c) }, "🗑") : el("span", { style: "width:30px" }));
    }));
    $("optHideKids").checked = !!S.settings.hideChildren;
    $("quadList").replaceChildren(...[1, 2, 3, 4].map((q) => {
      const inp = el("input", { type: "text", value: quadName(q) });
      inp.onchange = () => { S.settings.quads = S.settings.quads || {}; const v = inp.value.trim(); if (v && v !== t("q" + q)) S.settings.quads[q] = v; else delete S.settings.quads[q]; saveSettings(); render(); };
      const sel = el("select", { title: t("quad_list") });
      fillSelect(sel, [["", t("quad_by_star")], ...S.lists.filter((l) => l.wellknownListName !== "flaggedEmails").map((l) => [l.id, "📁 " + l.displayName])], (S.settings.quadLists || {})[q] || "");
      sel.onchange = () => { S.settings.quadLists = Object.assign({}, S.settings.quadLists || {}, { [q]: sel.value }); saveSettings(); render(); };
      return el("li", { class: "quad-row" }, el("span", { class: "lock" }, QDOT[q]), inp, sel, el("span", { class: "muted small qd" }, t("qd" + q)));
    }));
  }
  async function retag(from, to) {
    const affected = S.tasks.filter((x) => cats(x).includes(from));
    for (const x of affected) await patchTask(x, { categories: cats(x).filter((c) => c !== from).concat(to ? [to] : []) }, true);
    return affected.length;
  }
  async function renameColumn(c, name) {
    if (!name || name === colName(c)) return;
    if (c.kind === "category") {
      const newCat = BOARD_PREFIX + name;
      if (S.settings.columns.some((k) => k !== c && k.category === newCat)) return toast(t("t_col_exists"));
      const old = c.category; c.category = newCat; c.name = name; saveSettings();
      const n = await retag(old, newCat); if (n) toast(t("t_updated", { n }));
    } else { c.name = name; saveSettings(); }
    render();
  }
  async function deleteColumn(c) {
    const n = S.tasks.filter((x) => cats(x).includes(c.category)).length;
    if (!confirm(t("c_delete_col", { name: colName(c) }) + (n ? "\n" + t("c_delete_col_n", { n }) : ""))) return;
    S.settings.columns = S.settings.columns.filter((k) => k !== c); saveSettings();
    await retag(c.category, null); renderSettings(); render();
  }
  function addColumn(name, silent) {
    name = name.trim(); if (!name) return;
    const cat = BOARD_PREFIX + name;
    if (S.settings.columns.some((c) => c.category === cat || colName(c) === name)) { if (!silent) toast(t("t_col_exists")); return; }
    const cols = S.settings.columns; const doneIdx = cols.findIndex((c) => c.status === "completed");
    const palette = ["#8764b8", "#ca5010", "#038387", "#c239b3", "#498205", "#986f0b"];
    cols.splice(doneIdx < 0 ? cols.length : doneIdx, 0, { id: "c" + Date.now() + cols.length, name, kind: "category", category: cat, color: palette[cols.length % palette.length] });
    saveSettings(); if (!silent) renderSettings(); render();
  }
  // Columns created on another device show up automatically
  function adoptColumnsFromTasks() {
    const known = new Set(S.settings.columns.map((c) => c.category).filter(Boolean));
    [...new Set(S.tasks.flatMap(cats).filter((c) => c.startsWith(BOARD_PREFIX) && !known.has(c)))].forEach((cat) => addColumn(cat.slice(BOARD_PREFIX.length), true));
  }

  // ---------- Loading ----------
  function detectQuadLists() {
    if (S.settings.quadLists !== undefined) return; // already configured (or turned off) by the user
    const pats = { 1: /^(do first|do now|zrób teraz|zrob teraz)/i, 2: /^(sc?hedule|plan|zaplanuj)/i, 3: /^(delegate|deleguj)/i, 4: /^(later|eliminate|delete|później|pozniej|usuń)/i };
    const m = {}; let n = 0;
    for (const q of [1, 2, 3, 4]) { const l = S.lists.find((k) => k.wellknownListName !== "flaggedEmails" && pats[q].test(k.displayName.trim())); if (l) { m[q] = l.id; n++; } }
    if (n >= 2) { S.settings.quadLists = m; saveSettings(); toast(t("t_quad_lists"), 5000); }
  }
  async function loadAll() {
    try {
      const d = await API.loadAll(); S.lists = d.lists; S.tasks = d.tasks;
      detectQuadLists(); adoptColumnsFromTasks(); render(); refreshDrawer();
      if (d.failed && d.failed.length) toast("⚠ " + t("t_list_failed") + " " + d.failed.join(", "), 6000);
    } catch (e) { fail(e); }
  }
  async function start() {
    loadSettings(); LANG = pickLang(); applyI18n(); applyTheme(); render();
    if (DEMO) { $("banner").classList.remove("hidden"); $("who").textContent = "Demo"; return loadAll(); }
    try {
      await initAuth();
      try { await getToken(false); }
      catch (e) { $("signin").classList.remove("hidden"); $("board").classList.add("hidden"); return; }
      afterSignIn();
    } catch (e) { fail(e); }
  }
  async function afterSignIn() {
    $("signin").classList.add("hidden"); render();
    try { S.user = await API.me(); $("who").textContent = S.user; } catch (e) {}
    loadAll();
  }
  function updateItem() {
    let item = null;
    try { item = S.inOutlook ? Office.context.mailbox.item : null; } catch (e) {}
    S.item = item && item.itemType === "message" && item.itemId ? item : null;
    $("btnFromEmail").classList.toggle("hidden", !S.item || DEMO);
  }

  // ---------- Wire up ----------
  function wire() {
    const cur = () => findTask(S.openId);
    $("tabs").addEventListener("click", (e) => { const v = e.target.dataset && e.target.dataset.view; if (v) { S.view = v; render(); } });
    $("btnRefresh").onclick = loadAll;
    $("btnTheme").onclick = () => { const order = ["auto", "light", "dark"]; S.settings.theme = order[(order.indexOf(S.settings.theme || "auto") + 1) % 3]; saveSettings(); applyTheme(); toast(t("theme") + ": " + t("th_" + S.settings.theme), 1500); };
    $("btnSettings").onclick = () => { renderSettings(); $("setModal").classList.remove("hidden"); };
    $("setClose").onclick = () => $("setModal").classList.add("hidden");
    $("setModal").addEventListener("click", (e) => { if (e.target.id === "setModal") $("setModal").classList.add("hidden"); });
    $("segTheme").onclick = (e) => { const v = e.target.dataset.val; if (!v) return; S.settings.theme = v; saveSettings(); applyTheme(); renderSettings(); };
    $("segLang").onclick = (e) => { const v = e.target.dataset.val; if (!v) return; S.settings.lang = v; saveSettings(); LANG = pickLang(); applyI18n(); renderSettings(); render(); refreshDrawer(); };
    $("optHideKids").onchange = (e) => { S.settings.hideChildren = e.target.checked; saveSettings(); render(); };
    $("colForm").onsubmit = (e) => { e.preventDefault(); addColumn($("colNewName").value); $("colNewName").value = ""; };
    $("search").oninput = (e) => { S.search = e.target.value; render(); };
    $("listFilter").onchange = (e) => { S.listFilter = e.target.value; render(); };
    $("labelFilter").onchange = (e) => { S.labelFilter = e.target.value; render(); };
    $("btnSignIn").onclick = async () => { try { await getToken(true); afterSignIn(); } catch (e) { fail(e); } };
    try { matchMedia("(prefers-color-scheme: dark)").addEventListener("change", applyTheme); } catch (e) {}

    // quick add
    $("qaInput").addEventListener("input", (e) => { $("qaPreview").replaceChildren(...(e.target.value.trim() ? chipsFor(parseQuick(e.target.value)) : [])); });
    $("quickAdd").onsubmit = async (e) => {
      e.preventDefault(); const v = $("qaInput").value; if (!v.trim()) return;
      $("qaInput").value = ""; $("qaPreview").replaceChildren();
      const x = await createFromQuick(v); if (x) toast(t("t_added") + x.title);
    };

    // task from the open email
    $("btnFromEmail").onclick = async () => {
      const list = (S.listFilter && writableList(S.listFilter)) || defaultList();
      toast(t("t_from_email"), 60000);
      try { const { task, copied, skipped } = await API.taskFromCurrentEmail(list.id); S.tasks.push(task); render(); openDrawer(task.id); toast((copied ? t("t_created_atts", { n: copied }) : t("t_created")) + (skipped ? " · " + t("t_atts_skipped", { n: skipped }) : ""), skipped ? 6000 : 2600); }
      catch (e) { fail(e); }
    };

    // drawer
    $("drawerClose").onclick = closeDrawer;
    $("btnDelete").onclick = () => cur() && deleteTask(cur());
    $("dCheck").onclick = () => cur() && toggleDone(cur());
    $("dStar").onclick = () => cur() && toggleImportant(cur());
    $("dTitle").onchange = (e) => { const x = cur(); const v = e.target.value.trim(); if (x && v && v !== x.title) patchTask(x, { title: v }); };
    $("dNotes").onchange = (e) => { const x = cur(); if (x) patchParts(x, (p) => (p.notes = e.target.value.replace(/\s+$/, ""))); };
    $("dPerson").onchange = (e) => { const x = cur(); if (x) patchParts(x, (p) => (p.person = e.target.value.trim())); };
    $("dParent").onchange = (e) => { const x = cur(); if (x) setParent(x, findTask(e.target.value) || null); };
    $("dChildForm").onsubmit = async (e) => {
      e.preventDefault(); const x = cur(); const v = $("dChildInput").value.trim(); if (!x || !v) return;
      $("dChildInput").value = "";
      const k = await createFromQuick(v, { parent: x, listId: x.listId }); if (k) { renderChildren(x); render(); }
    };
    $("dCommentForm").onsubmit = (e) => {
      e.preventDefault(); const x = cur(); const v = $("dCommentInput").value.trim(); if (!x || !v) return;
      $("dCommentInput").value = "";
      patchParts(x, (p) => p.comments.push({ ts: stampFull(), text: v }));
    };
    $("dCommentInput").addEventListener("keydown", (e) => { if (e.key === "Enter" && (e.ctrlKey || e.metaKey)) $("dCommentForm").requestSubmit(); });
    $("dLabels").onchange = (e) => { const x = cur(); if (x) patchTask(x, { categories: withLabels(x, e.target.value.split(",").map((s) => s.trim().replace(/^@/, ""))) }); };
    $("dColumn").onchange = (e) => { const x = cur(); const c = S.settings.columns.find((k) => k.id === e.target.value); if (x && c) moveToColumn(x, c); };
    $("dPriority").onchange = (e) => { const x = cur(); if (x) setQuad(x, +e.target.value); };
    $("dList").onchange = async (e) => {
      const x = cur(); if (!x) return;
      const id = e.target.value; e.target.disabled = true;
      const copy = await moveTask(x, id);
      if (copy) openDrawer(copy.id); else { e.target.value = x.listId; e.target.disabled = false; }
    };
    $("dDue").onchange = (e) => {
      const x = cur(); if (!x) return; const v = e.target.value;
      const patch = { dueDateTime: dueObj(v) };
      if (x.recurrence) patch.recurrence = v ? recurObj(recurOf(x), v) : null;
      patchTask(x, patch);
    };
    $("dReminder").onchange = (e) => { const x = cur(); if (x) patchTask(x, reminderPatch(dueOf(x), e.target.value)); };
    $("dRepeat").onchange = (e) => {
      const x = cur(); if (!x) return; const v = e.target.value; const due = dueOf(x) || todayYmd();
      patchTask(x, v ? { dueDateTime: dueObj(due), recurrence: recurObj(v, due) } : { recurrence: null });
    };
    $("dSubForm").onsubmit = async (e) => {
      e.preventDefault(); const x = cur(); const v = $("dSubInput").value.trim(); if (!x || !v) return;
      $("dSubInput").value = "";
      try { const s = await API.addStep(x, v); (x.checklistItems = x.checklistItems || []).push(s); renderSteps(x); render(); } catch (err) { fail(err); }
    };
    $("dFile").onchange = (e) => { const x = cur(); if (x) attachFiles(x, e.target.files); e.target.value = ""; };
    const dz = $("dDrop");
    dz.addEventListener("dragover", (e) => { if (hasFiles(e)) { e.preventDefault(); dz.classList.add("over"); } });
    dz.addEventListener("dragleave", () => dz.classList.remove("over"));
    dz.addEventListener("drop", (e) => { e.preventDefault(); dz.classList.remove("over"); const x = cur(); if (x) attachFiles(x, e.dataTransfer.files); });

    // Ctrl+V screenshots: attach to the open task, or create a new task with the image
    document.addEventListener("paste", async (e) => {
      const files = Array.from((e.clipboardData && e.clipboardData.items) || []).filter((i) => i.kind === "file").map((i) => i.getAsFile()).filter(Boolean);
      if (!files.length) return;
      e.preventDefault();
      const stamp = nowStamp();
      const named = files.map((f, i) => (!f.name || f.name === "image.png") ? new File([f], t("screenshot") + " " + stamp.replace(":", "-") + (i ? "-" + i : "") + ".png", { type: f.type || "image/png" }) : f);
      let x = cur();
      if (!x) { x = await createFromQuick(t("screenshot") + " " + stamp); if (!x) return; openDrawer(x.id); }
      attachFiles(x, named);
    });

    document.addEventListener("keydown", (e) => {
      const typing = /INPUT|TEXTAREA|SELECT/.test(document.activeElement.tagName);
      if (e.key === "Escape") { closeMenus(); if (!$("setModal").classList.contains("hidden")) $("setModal").classList.add("hidden"); else if (S.openId) closeDrawer(); }
      if (!typing && (e.key === "q" || e.key === "Q") && !e.ctrlKey && !e.metaKey && !e.altKey) { e.preventDefault(); $("qaInput").focus(); }
    });
    document.addEventListener("click", closeMenus);
  }

  // ---------- Boot ----------
  wire();
  let booted = false;
  const boot = (info) => {
    if (booted) return; booted = true;
    S.inOutlook = !!(info && info.host === "Outlook");
    if (S.inOutlook) {
      updateItem();
      try { Office.context.mailbox.addHandlerAsync(Office.EventType.ItemChanged, updateItem); } catch (e) {}
      try { Office.context.mailbox.addHandlerAsync(Office.EventType.OfficeThemeChanged, applyTheme); } catch (e) {}
    }
    start();
  };
  if (window.Office && Office.onReady) { Office.onReady(boot); setTimeout(() => boot(null), 4000); }
  else boot(null);
})();
