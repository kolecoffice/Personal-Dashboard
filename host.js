/* Personal Dashboard, web version.
   Signs in with Microsoft, then loads the private dashboard (code and styles) from the signed-in
   user's own OneDrive and talks to Microsoft Graph directly from the browser.
   This repository holds no data, no secrets and no personal settings: config.js only names the
   app registration (two public identifiers) and the OneDrive folder that holds the dashboard. */
(() => {
  "use strict";
  const C = Object.assign({ clientId: "", tenantId: "", appFolder: "", css: "command-center.css", js: "command-center.js", excel: "vendor/exceljs.min.js" }, window.CC_CONFIG || {});
  const SCOPES = ["User.Read", "Files.ReadWrite", "Calendars.Read", "Mail.ReadBasic"];
  const GRAPH = "https://graph.microsoft.com/v1.0";
  const HOME = location.origin + location.pathname.replace(/index\.html$/i, "");
  const $ = s => document.querySelector(s);
  const sleep = ms => new Promise(r => setTimeout(r, ms));
  const fail = (message, code) => Object.assign(new Error(message), { code });
  const msgOf = e => String((e && (e.errorMessage || e.message)) || e || "Unknown error").slice(0, 400);
  let pca = null, account = null;

  /* ---------- sign-in screen ---------- */
  function gate(msg, o = {}) {
    $("#cc-app").hidden = true; $("#cc-gate").hidden = false;
    const m = $("#cc-msg"); m.textContent = msg || ""; m.hidden = !msg;
    $("#cc-signin").hidden = !o.signin;
    const e = $("#cc-err"); e.textContent = o.err || ""; e.hidden = !o.err;
  }

  /* ---------- Microsoft sign-in (MSAL, authorization code with PKCE; no secrets) ---------- */
  const isId = s => /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i.test(String(s || ""));
  function signinError(e) {
    const m = msgOf(e), code = String((e && e.errorCode) || "");
    const policy = /AADSTS5000211|AADSTS500021|AADSTS53003|tenant restriction|restrict-access|blocked by (your )?(organization|conditional access)|access policy/i.test(m + " " + code);
    return policy
      ? "Microsoft refused this sign-in because of a policy on this computer or network. That block is set by the organization that manages it, so this account can't be used here.\n\n" + m
      : "Microsoft sign-in didn't finish: " + m;
  }
  async function boot() {
    if (!window.msal || !window.msal.PublicClientApplication) return gate("", { err: "The sign-in library didn't load. Reload the page; if it keeps happening, this network may be blocking the site's files." });
    if (!isId(C.clientId) || !isId(C.tenantId)) return gate("Setup isn't finished: add the app's client ID and tenant ID to config.js.");
    pca = new window.msal.PublicClientApplication({
      auth: { clientId: C.clientId, authority: "https://login.microsoftonline.com/" + C.tenantId, redirectUri: HOME, postLogoutRedirectUri: HOME },
      cache: { cacheLocation: "sessionStorage" }
    });
    try { await pca.initialize(); } catch (e) { return gate("", { err: "Sign-in couldn't start: " + msgOf(e) }); }
    let res = null;
    try { res = await pca.handleRedirectPromise(); } catch (e) { return gate("", { signin: true, err: signinError(e) }); }
    account = (res && res.account) || pca.getActiveAccount() || pca.getAllAccounts()[0] || null;
    if (!account) return gate("", { signin: true });
    pca.setActiveAccount(account);
    try { await loadApp(); }
    catch (e) { gate("", { signin: e && e.code === "host_auth", err: "The dashboard couldn't load: " + msgOf(e) }); }
  }
  function signIn() {
    if (!pca) return;
    gate("Opening Microsoft sign-in…");
    pca.loginRedirect({ scopes: SCOPES, prompt: "select_account" }).catch(e => gate("", { signin: true, err: signinError(e) }));
  }
  function signOut() {
    if (!pca) return;
    const a = account; account = null;
    pca.logoutRedirect({ account: a, postLogoutRedirectUri: HOME }).catch(() => location.reload());
  }
  async function token(force) {
    try { return (await pca.acquireTokenSilent({ scopes: SCOPES, account, forceRefresh: !!force })).accessToken; }
    catch (e) {
      const IR = window.msal.InteractionRequiredAuthError;
      const interactive = (IR && e instanceof IR) || /interaction_required|login_required|consent_required|no_tokens_found|invalid_grant|no_account/i.test(String((e && (e.errorCode || e.message)) || ""));
      if (!interactive) throw fail("Couldn't get a Microsoft 365 sign-in token: " + msgOf(e), "server_unavailable");
      const last = Number(sessionStorage.getItem("cc.redirectAt")) || 0;
      if (Date.now() - last > 60000) {
        sessionStorage.setItem("cc.redirectAt", String(Date.now()));
        await pca.acquireTokenRedirect({ scopes: SCOPES, account });
        return new Promise(() => {});
      }
      throw fail("Your Microsoft sign-in needs renewing. Sign out, then sign in again.", "host_auth");
    }
  }

  /* ---------- Microsoft Graph ---------- */
  async function graph(path, opts = {}, tries = 2, force = false) {
    const get = !opts.method || opts.method === "GET";
    const tok = await token(force);
    let r;
    try { r = await fetch(/^https:/.test(path) ? path : GRAPH + path, Object.assign({}, opts, { headers: Object.assign({ Authorization: "Bearer " + tok }, opts.headers || {}) })); }
    catch (e) {
      if (get && tries > 1) { await sleep(1500); return graph(path, opts, tries - 1); }
      throw fail("Couldn't reach Microsoft 365. Check the connection and try again.", "server_unavailable");
    }
    if (r.ok) return r;
    if (r.status === 401 && tries > 1) return graph(path, opts, tries - 1, true);
    if (get && tries > 1 && (r.status === 429 || r.status >= 500)) { await sleep(Math.min(8000, 1000 * (parseFloat(r.headers.get("Retry-After")) || 1.5))); return graph(path, opts, tries - 1); }
    let detail = ""; try { const j = await r.json(); detail = (j && j.error && j.error.message) || ""; } catch (e) {}
    if (r.status === 401) throw fail("Your Microsoft sign-in expired. Sign out, then sign in again.", "host_auth");
    if (r.status === 403) throw fail("Microsoft 365 refused access; the app registration may be missing a permission." + (detail ? " (" + detail + ")" : ""), "host_forbidden");
    if (r.status === 404) throw fail("The file wasn't found in OneDrive.", "bad_file");
    if (r.status === 412) throw fail("The file changed while saving. Try again.", "host_conflict");
    if (r.status === 429 || r.status >= 500) throw fail("Microsoft 365 is busy. Try again in a moment.", "server_unavailable");
    throw fail("Microsoft 365 error " + r.status + (detail ? ": " + detail : ""), "host_error");
  }
  const ETAG = {};
  async function meta(path) {
    let j = await (await graph(path)).json();
    if (!j["@microsoft.graph.downloadUrl"] && !j.folder) j = await (await graph(path + (path.includes("?") ? "&" : "?") + "$select=id,name,eTag,size,file,@microsoft.graph.downloadUrl")).json();
    return j;
  }
  async function bytesOf(m) {
    const u = m && m["@microsoft.graph.downloadUrl"];
    if (!u) throw fail("OneDrive didn't return a download link for " + ((m && m.name) || "the file") + ".", "bad_file");
    let f;
    try { f = await fetch(u, { cache: "no-store" }); } catch (e) { throw fail("Couldn't download " + (m.name || "the file") + " from OneDrive.", "server_unavailable"); }
    if (!f.ok) throw fail("OneDrive download failed (" + f.status + ").", f.status >= 500 ? "server_unavailable" : "bad_file");
    return f.arrayBuffer();
  }
  const itemPath = (drive, item) => "/drives/" + encodeURIComponent(drive) + "/items/" + encodeURIComponent(item);
  function parseUri(uri) {
    const m = /^file:\/\/\/([^/]+)\/([^/?#]+)$/.exec(String(uri || ""));
    if (!m) throw fail("Unknown file reference.", "bad_file");
    return { drive: decodeURIComponent(m[1]), item: decodeURIComponent(m[2]) };
  }

  /* ---------- workbooks: the same sheet text the connector returns ---------- */
  let XLP = null;
  function excel() {
    if (window.ExcelJS) return Promise.resolve(window.ExcelJS);
    if (!XLP) XLP = new Promise((res, rej) => {
      const s = document.createElement("script"); s.src = C.excel;
      s.onload = () => (window.ExcelJS ? res(window.ExcelJS) : rej(fail("The Excel reader didn't load.", "host_error")));
      s.onerror = () => { XLP = null; rej(fail("The Excel reader didn't load.", "host_error")); };
      document.head.appendChild(s);
    });
    return XLP;
  }
  function cellText(v) {
    if (v === null || v === undefined) return "";
    if (v instanceof Date) return isNaN(v) ? "" : v.toISOString().slice(0, 10);
    if (typeof v === "object") {
      if ("result" in v) return cellText(v.result);
      if (Array.isArray(v.richText)) return v.richText.map(t => (t && t.text) || "").join("").replace(/[\t\r\n]+/g, " ");
      if ("text" in v) return cellText(v.text);
      if ("error" in v) return String(v.error);
      return "";
    }
    return String(v).replace(/[\t\r\n]+/g, " ");
  }
  async function xlsxText(buf) {
    const X = await excel(), wb = new X.Workbook();
    await wb.xlsx.load(buf);
    const out = [];
    wb.eachSheet(ws => {
      out.push("## Sheet: " + ws.name);
      ws.eachRow({ includeEmpty: false }, row => { const v = Array.isArray(row.values) ? row.values.slice(1) : []; out.push(Array.from(v, cellText).join("\t")); });
      out.push("");
    });
    return out.join("\n");
  }

  /* ---------- the four connector tools the dashboard uses, on Graph ---------- */
  async function readResource(input) {
    const { drive, item } = parseUri(input.uri);
    const m = await meta(itemPath(drive, item));
    if (m.eTag) ETAG[item] = m.eTag;
    const buf = await bytesOf(m);
    const book = /\.xlsx$/i.test(m.name || "");
    const text = book ? await xlsxText(buf) : new TextDecoder("utf-8").decode(buf);
    let payload = text;
    if (!book) { try { payload = JSON.parse(text); } catch (e) {} }
    return { content: [{ type: "text", text }], payload };
  }
  function b64bytes(s) { const bin = atob(String(s)); const u = new Uint8Array(bin.length); for (let i = 0; i < bin.length; i++) u[i] = bin.charCodeAt(i); return u; }
  async function updateFile(input) {
    const bin = input.contentBase64 != null;
    const body = bin ? b64bytes(input.contentBase64) : new TextEncoder().encode(String(input.content == null ? "" : input.content));
    const headers = { "Content-Type": bin ? "application/octet-stream" : "application/json" };
    if (ETAG[input.itemId]) headers["If-Match"] = ETAG[input.itemId];
    const r = await graph(itemPath(input.driveId, input.itemId) + "/content", { method: "PUT", headers, body });
    let j = {}; try { j = await r.json(); } catch (e) {}
    if (j.eTag) ETAG[input.itemId] = j.eTag;
    const out = { ok: true, size: j.size };
    return { content: [{ type: "text", text: JSON.stringify(out) }], payload: out };
  }
  const utcDay = s => new Date(Date.parse(String(s).replace(/(\.\d+)?$/, "") + "Z") + 12 * 3600e3).toISOString().slice(0, 10);
  async function calendar(input) {
    const q = "startDateTime=" + encodeURIComponent(input.afterDateTime) + "&endDateTime=" + encodeURIComponent(input.beforeDateTime) +
      "&$top=" + Math.min(Number(input.limit) || 25, 50) + "&$orderby=start/dateTime&$select=subject,start,end,location,isAllDay,isCancelled,webLink";
    const j = await (await graph("/me/calendarView?" + q, { headers: { Prefer: 'outlook.timezone="UTC"' } })).json();
    const out = (j.value || []).filter(e => !e.isCancelled).map(e => {
      let start = e.start, end = e.end;
      if (e.isAllDay && start && start.dateTime) {
        start = { dateTime: utcDay(start.dateTime) + "T00:00:00", timeZone: "local" };
        if (end && end.dateTime) end = { dateTime: utcDay(end.dateTime) + "T00:00:00", timeZone: "local" };
      }
      return { subject: e.subject || "", start, end, isAllDay: !!e.isAllDay, location: (e.location && e.location.displayName) || "", webLink: e.webLink || "" };
    });
    return { content: out.map(x => ({ type: "text", text: JSON.stringify(x) })), payload: out };
  }
  async function mail(input) {
    const f = encodeURIComponent("receivedDateTime ge 1900-01-01T00:00:00Z and isRead eq false");
    const j = await (await graph("/me/mailFolders/inbox/messages?$filter=" + f + "&$orderby=receivedDateTime%20desc&$top=" + Math.min(Number(input.limit) || 25, 50) + "&$select=subject,from,receivedDateTime,webLink")).json();
    const items = (j.value || []).map(m => { const a = (m.from && m.from.emailAddress) || {}; return { subject: m.subject || "", senderName: a.name || a.address || "", sender: a.address || "", receivedDateTime: m.receivedDateTime, webLink: m.webLink || "" }; });
    const content = items.map(x => ({ type: "text", text: JSON.stringify(x) }));
    if (j["@odata.nextLink"]) content.push({ type: "text", text: JSON.stringify({ moreResults: true }) });
    return { content, payload: items };
  }
  function call(tool, input) {
    if (tool === "read_resource") return readResource(input || {});
    if (tool === "sharepoint_update_file") return updateFile(input || {});
    if (tool === "outlook_calendar_search") return calendar(input || {});
    if (tool === "outlook_email_search") return mail(input || {});
    return Promise.reject(fail("Not available in the web version.", "not_available"));
  }

  /* ---------- watched reads: fetch now, then on an interval and when the tab comes back ---------- */
  const WATCHES = new Set();
  function watchTool(server, tool, input, handler, opts) {
    opts = opts || {};
    const w = { tool, input: JSON.stringify(input || {}), last: 0, stale: (opts.cache && opts.cache.staleTime) || 60000, alive: true, busy: false };
    w.run = async () => {
      if (!w.alive || w.busy) return;
      w.busy = true; w.last = Date.now();
      try { const result = await call(tool, input); if (w.alive) handler({ type: "data", result }); }
      catch (error) { if (w.alive) handler({ type: "error", error }); }
      finally { w.busy = false; }
    };
    WATCHES.add(w); w.run();
    const iv = opts.refetchInterval ? setInterval(w.run, Math.max(60000, opts.refetchInterval)) : null;
    return () => { w.alive = false; WATCHES.delete(w); if (iv) clearInterval(iv); };
  }
  function invalidate(server, tool, input) {
    const key = input ? JSON.stringify(input) : null;
    for (const w of WATCHES) if (!tool || (w.tool === tool && (!key || w.input === key))) w.run();
    return Promise.resolve();
  }
  document.addEventListener("visibilitychange", () => {
    if (document.visibilityState === "visible") for (const w of WATCHES) if (Date.now() - w.last > w.stale) w.run();
  });
  const MCP = { callTool: (server, tool, input) => call(tool, input), watchTool, invalidate, listTools: () => Promise.resolve({ servers: [] }) };

  /* ---------- load the private dashboard from OneDrive ---------- */
  async function loadApp() {
    gate("Loading your Personal Dashboard…");
    if (!C.appFolder) throw fail("config.js doesn't name the OneDrive folder that holds the dashboard.", "host_error");
    const base = String(C.appFolder).replace(/\/+$/, "");
    const p = n => "/me/drive/root:" + (base + "/" + n).split("/").map(encodeURIComponent).join("/");
    const [css, js] = await Promise.all([C.css, C.js].map(async n => new TextDecoder("utf-8").decode(await bytesOf(await meta(p(n))))));
    const st = document.createElement("style"); st.id = "cc-app-style"; st.textContent = css; document.head.appendChild(st);
    window.ccHost = { web: true, excelSrc: C.excel, footer: () => '<div class="cc-host">Web version · signed in with Microsoft<button type="button" data-host="signout">Sign out</button></div>' };
    window.claude = { use: cap => Promise.resolve(cap === "mcp" ? MCP : null) };
    $("#cc-gate").hidden = true; $("#cc-app").hidden = false;
    sessionStorage.removeItem("cc.redirectAt");
    const s = document.createElement("script"); s.textContent = js + "\n//# sourceURL=command-center.js"; document.body.appendChild(s);
    setTimeout(() => { if (!$("#rail").innerHTML.trim()) gate("", { err: "The dashboard code didn't start. Reload the page; if it keeps happening, the file in OneDrive may be damaged." }); }, 8000);
  }

  document.addEventListener("click", ev => {
    const b = ev.target.closest("[data-host]"); if (!b) return;
    ev.preventDefault();
    if (b.dataset.host === "signin") signIn();
    else if (b.dataset.host === "signout") signOut();
  });
  boot();
})();
