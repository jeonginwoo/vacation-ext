// Power Apps 페이지(MAIN world)에서 SharePoint 커넥터 응답을 가로챕니다.
// 1) 페이지가 직접 하는 fetch/XHR 응답
// 2) Web Worker가 페이지로 보내는 메시지 (워커 코드는 건드리지 않고 메시지만 읽음)
// 휴가/공휴일 리스트에 필요한 필드만 추려서 relay.js로 넘기고, 진단 정보도 함께 보냅니다.
(() => {
  if (window.__vacationBoardHooked) return;
  window.__vacationBoardHooked = true;

  const ITEMS_RE = /\/apis\/sharepointonline\/.*?\/tables\/([0-9a-f-]{36})\/items/i;
  const CONNECTOR_RE = /environment\.api\.powerplatform\.com|\/apis\/sharepointonline\//i;
  const VACATION_FIELDS = ["ID", "UserName", "UserEmail", "UserDeptName", "TypeName", "HalfName",
    "UseDate", "Period", "UseYear", "CancelYN"];
  const HOLIDAY_FIELDS = ["ID", "Title", "HolidayDate", "HolidayType"];

  // Leave balance lists (one row per employee): name, email, granted / used / remaining days.
  const BALANCE_LISTS = {
    "01674c22-0fb3-4c8a-9b92-a60a6e54ca1a": "annual",      // annual leave (one row per user per Year)
    "bbaac026-ede5-4d45-8268-45dd3ec13015": "longService", // long-service leave (no Year column)
  };
  const BALANCE_SELECT = {
    annual: "ID,UserName,UserEmail,Year,TotalAnnualCount,UseAnnualCount,RemainAnnualCount",
    longService: "ID,UserName,UserEmail,TotalAnnualCount,UseAnnualCount,RemainAnnualCount",
  };
  let ownEmail = null; // learned from the app's own "UserEmail eq '...'" filters

  // Auto refresh: the same list queries the app sends when the leave screen is opened.
  // They are sent from this page with the app's own request headers (kept in memory only).
  const REFRESH_QUERIES = [
    ["7a9a67ad-a6e6-4242-9e82-9b84c9cd74dc", "HalfName,ID,Period,Title,TypeName,UseDate,UserDeptName,UserEmail,UserName,UseYear"],
    ["7a9a67ad-a6e6-4242-9e82-9b84c9cd74dc", "CancelYN,ID,UseYear"],
    ["ce4b7dda-cece-42d2-a009-d257973fef03", "HalfName,ID,Period,Title,TypeName,UseDate,UserDeptName,UserEmail,UserName,UseYear"],
    ["ce4b7dda-cece-42d2-a009-d257973fef03", "CancelYN,ID,UseYear"],
    ["ed13b1cc-b5ff-4f5b-a210-bd286adc5f57", "HolidayDate,HolidayType,ID,Title"],
  ];

  // Approval workflow lists: leave requests and cancellations that are still being approved.
  // The leave history lists above only get rows once a request is fully approved.
  // Doc: one row per approval document (status, requester); the form lists hold the dates, joined by DocID.
  const WORKFLOW = {
    doc: ["2ebbd600-f74c-40d0-9cdb-b6fccb389f7a", "ID,DocID,FormID,Status,CreatorName,CreatorEmail,CreatorDeptName,CurrentStepNo"],
    forms: [
      ["379bb76a-8947-43f9-ac53-584d3b023c32", "ID,DocID,TypeName,HalfType,StartDate,EndDate,MinusDay,CancelYN"], // 휴가신청서
      ["20364543-3982-43ae-98aa-617770f20d7f", "ID,DocID,TypeName,HalfType,StartDate,EndDate,MinusDay,CancelYN"], // 휴가신청서-근속
    ],
    cancel: ["32ee6faf-3259-4234-8743-f09767f3efe0", "ID,DocID,TargetDocID,CancelVacationTypeName,CancelStartDate,CancelEndDate,CancelMinus"],
  };
  const PENDING_STATUS = "진행중";

  function post(msg) {
    try { window.postMessage({ __vacationBoard: true, ...msg }, "*"); } catch {}
  }
  function diag(type, data) {
    post({ kind: "diag", origin: location.origin, type, data });
  }

  function pick(obj, fields) {
    const out = {};
    for (const f of fields) if (f in obj) out[f] = obj[f];
    return out;
  }

  function kindOf(sample) {
    if (!sample || typeof sample !== "object") return null;
    if ("UseDate" in sample || "UseYear" in sample) return "vacation";
    if ("HolidayDate" in sample) return "holiday";
    return null;
  }

  function urlInfo(url) {
    const m = url ? ITEMS_RE.exec(url) : null;
    let filtered = true, top = null;
    if (m) {
      try {
        const u = new URL(url, location.href);
        filtered = u.searchParams.has("$filter");
        top = Number(u.searchParams.get("$top")) || null;
      } catch {}
    }
    return { listId: m ? m[1].toLowerCase() : null, filtered, top };
  }

  function emit(items, url, hasNextLink, via) {
    const kind = kindOf(items[0]);
    if (!kind) return false;
    const info = urlInfo(url);
    post({
      kind,
      listId: info.listId ?? `unknown-${kind}`,
      // 리스트를 알 수 없으면 정리(삭제) 판단을 하지 않도록 filtered로 취급
      filtered: info.listId ? info.filtered : true,
      top: info.top,
      hasNextLink: Boolean(hasNextLink),
      items: items.map((v) => pick(v, kind === "vacation" ? VACATION_FIELDS : HOLIDAY_FIELDS)),
    });
    diag("captured", { via, kind, listId: info.listId, count: items.length });
    return true;
  }

  const MARKERS = ['"UseDate"', '"UseYear"', '"HolidayDate"'];
  const hasMarker = (text) => MARKERS.some((m) => text.includes(m));

  function parse(text) {
    if (typeof text !== "string") return text;
    try { return JSON.parse(text); } catch {}
    // BOM, XSSI 접두어 등이 붙은 경우 첫 '{' 부터 다시 시도
    const i = text.indexOf("{");
    if (i > 0) { try { return JSON.parse(text.slice(i)); } catch {} }
    return null;
  }

  // ArrayBuffer/TypedArray → 문자열 (gzip이면 풀어서)
  async function bytesToText(buf) {
    const bytes = buf instanceof ArrayBuffer ? new Uint8Array(buf)
      : new Uint8Array(buf.buffer, buf.byteOffset, buf.byteLength);
    if (bytes[0] === 0x1f && bytes[1] === 0x8b && typeof DecompressionStream !== "undefined") {
      const stream = new Blob([bytes]).stream().pipeThrough(new DecompressionStream("gzip"));
      return await new Response(stream).text();
    }
    return new TextDecoder().decode(bytes);
  }

  // XHR 응답을 responseType과 상관없이 JSON으로 읽습니다.
  async function readXhrBody(xhr) {
    const rt = xhr.responseType;
    const r = xhr.response;
    const meta = { rt, ctor: r?.constructor?.name ?? null, ct: xhr.getResponseHeader("content-type") };
    let text = null;
    if (rt === "json") return { body: r, meta };
    if (rt === "" || rt === "text") text = xhr.responseText;
    else if (rt === "arraybuffer" && r) text = await bytesToText(r);
    else if (rt === "blob" && r) text = await bytesToText(await r.arrayBuffer());
    if (text != null) {
      meta.len = text.length;
      meta.code0 = text.charCodeAt(0);
    }
    return { body: parse(text), meta };
  }

  function num(v) { const n = Number(v); return Number.isFinite(n) ? n : null; }

  // balance rows: everyone's (for the leave status popup) + the signed-in user's own
  function handleBalance(listId, rows, via) {
    const kind = BALANCE_LISTS[listId] ?? (("Year" in rows[0]) ? "annual" : "longService");
    if ("UserName" in rows[0]) {
      post({
        kind: "balances", balanceKind: kind,
        rows: rows.map((r) => ({
          name: String(r.UserName ?? "").trim(),
          email: String(r.UserEmail ?? "").toLowerCase(),
          year: r.Year != null ? String(r.Year) : null,
          total: num(r.TotalAnnualCount),
          used: num(r.UseAnnualCount),
          remain: num(r.RemainAnnualCount),
        })),
      });
    }
    if (!ownEmail) { diag("balance", { via, kind, skipped: "email unknown" }); return; }
    const mine = rows.filter((r) => String(r.UserEmail ?? "").toLowerCase() === ownEmail);
    if (!mine.length) return;
    const year = String(new Date(Date.now() + 9 * 3600e3).getUTCFullYear());
    const row = mine.find((r) => String(r.Year ?? "") === year)
      ?? mine.sort((a, b) => String(b.Year ?? "").localeCompare(String(a.Year ?? "")))[0];
    const total = num(row.TotalAnnualCount);
    const remain = num(row.RemainAnnualCount);
    const used = num(row.UseAnnualCount) ?? (total != null && remain != null ? total - remain : null);
    post({ kind: "balance", balanceKind: kind, listId, year: row.Year != null ? String(row.Year) : null, total, used, remain });
    diag("balance", { via, kind });
  }

  function handleResponse(url, body, via, meta) {
    const info = urlInfo(url);
    if (!body || !Array.isArray(body.value)) {
      diag("parsed", {
        via, listId: info.listId, ok: false,
        shape: body && typeof body === "object" ? Object.keys(body).slice(0, 10) : typeof body,
        ...(meta ?? {}),
      });
      return;
    }
    if (body.value.length === 0) return;
    if ("RemainAnnualCount" in body.value[0] && !("StartDate" in body.value[0])) { handleBalance(info.listId, body.value, via); return; }
    if (!emit(body.value, url, body["@odata.nextLink"], via)) {
      diag("parsed", { via, listId: info.listId, ok: true, kind: null, keys: Object.keys(body.value[0]).slice(0, 15) });
    }
  }

  /* ---------- 1) fetch / XHR ---------- */

  const origFetch = window.fetch;
  if (origFetch) {
    window.fetch = async function (input, init) {
      const res = await origFetch.apply(this, arguments);
      try {
        const url = typeof input === "string" ? input : input?.url ?? String(input);
        if (CONNECTOR_RE.test(url)) {
          diag("request", { via: "fetch", items: ITEMS_RE.test(url), status: res.status });
          if (ITEMS_RE.test(url) && res.ok) {
            res.clone().text().then((t) => handleResponse(url, parse(t), "fetch")).catch(() => {});
          }
        }
      } catch {}
      return res;
    };
  }

  const origSetHeader = XMLHttpRequest.prototype.setRequestHeader;
  XMLHttpRequest.prototype.setRequestHeader = function (name, value) {
    if (this.__vbUrl && CONNECTOR_RE.test(this.__vbUrl)) (this.__vbHeaders ||= {})[name] = value;
    return origSetHeader.apply(this, arguments);
  };

  let replayed = false;      // automatic replay runs once per page load
  let lastTemplate = null;   // most recent successful list request (freshest token) for on-demand refreshes
  function replay(templateUrl, headers, force = false) {
    if (replayed && !force) return;
    replayed = true;
    learnEmailFromHeaders(headers); // before the balance lists come back
    const base = templateUrl.slice(0, templateUrl.indexOf("/tables/") + "/tables/".length);
    const queries = REFRESH_QUERIES.map(([listId, select]) => `${base}${listId}/items?%24select=${encodeURIComponent(select)}`);
    // leave balances of everyone (same lists the app loads on its leave screen)
    for (const [listId, kind] of Object.entries(BALANCE_LISTS)) {
      queries.push(`${base}${listId}/items?%24select=${encodeURIComponent(BALANCE_SELECT[kind])}`);
    }
    let pending = queries.length + 1; // + the approval workflow lists
    let ok = 0;
    const done = () => {
      // small delay so the captured responses reach the extension before the window is closed
      if (--pending === 0) setTimeout(() => post({ kind: "refresh-done", ok, total: queries.length }), 1500);
    };
    diag("replay", { count: queries.length + 1 });
    fetchWorkflow(base, headers).then((read) => { if (read) ok++; }).catch(() => {}).then(done);
    for (const url of queries) {
      fetchAll(url, headers).then(({ rows, complete, pages }) => {
        if (pages > 0) ok++;
        diag("replay-list", { listId: urlInfo(url).listId, pages, count: rows.length, complete });
        // one combined response per list; an incomplete one is marked so nothing gets cleaned up
        if (rows.length) handleResponse(url, { value: rows, "@odata.nextLink": complete ? undefined : "incomplete" }, "replay");
      }).catch(() => {}).then(done);
    }
  }

  // A list holds more rows than one request returns (500), and the newest rows come last, so read
  // the whole list page by page: ordered by ID, each page asks for the IDs after the previous one.
  const PAGE_SIZE = 500;
  const MAX_PAGES = 100;
  function getPage(url, headers) {
    return new Promise((resolve) => {
      const xhr = new XMLHttpRequest();
      xhr.open("GET", url);
      xhr.__vbReplay = true; // handled here, not by the patched send below
      for (const [k, v] of Object.entries(headers)) {
        try { xhr.setRequestHeader(k, v); } catch {}
      }
      xhr.addEventListener("loadend", () => {
        if (xhr.status < 200 || xhr.status >= 300) { resolve(null); return; }
        readXhrBody(xhr).then(({ body }) => resolve(Array.isArray(body?.value) ? body.value : null), () => resolve(null));
      });
      xhr.send();
    });
  }
  async function fetchAll(url, headers) {
    const rows = [];
    let lastId = 0;
    for (let pages = 0; pages < MAX_PAGES; pages++) {
      const filter = lastId ? `&%24filter=${encodeURIComponent(`ID gt ${lastId}`)}` : "";
      const page = await getPage(`${url}${filter}&%24orderby=${encodeURIComponent("ID asc")}&%24top=${PAGE_SIZE}`, headers);
      if (!page) return { rows, complete: false, pages };
      rows.push(...page);
      if (page.length < PAGE_SIZE) return { rows, complete: true, pages: pages + 1 };
      const maxId = Math.max(...page.map((r) => Number(r.ID) || 0));
      if (!(maxId > lastId)) return { rows, complete: false, pages: pages + 1 };
      lastId = maxId;
    }
    return { rows, complete: false, pages: MAX_PAGES };
  }

  // Leave requests / cancellations still in approval, joined from the workflow lists.
  // Posted as one snapshot, only when every list was read completely (otherwise the previous one stays).
  async function fetchWorkflow(base, headers) {
    const url = ([listId, select]) => `${base}${listId}/items?%24select=${encodeURIComponent(select)}`;
    const [doc, cancel, ...forms] = await Promise.all(
      [WORKFLOW.doc, WORKFLOW.cancel, ...WORKFLOW.forms].map((q) => fetchAll(url(q), headers)));
    const lists = [doc, cancel, ...forms];
    diag("replay-workflow", { counts: lists.map((l) => l.rows.length), complete: lists.map((l) => l.complete) });
    if (!lists.every((l) => l.complete && l.pages > 0)) return false;

    const s = (v) => (v == null ? "" : typeof v === "object" ? String(v.Value ?? "") : String(v)).trim();
    const formByDoc = new Map();
    for (const l of forms) for (const r of l.rows) if (r.DocID) formByDoc.set(s(r.DocID), r);
    const cancelByDoc = new Map(cancel.rows.filter((r) => r.DocID).map((r) => [s(r.DocID), r]));

    const items = [];
    for (const d of doc.rows) {
      if (s(d.Status) !== PENDING_STATUS) continue;
      const docId = s(d.DocID);
      const who = {
        docId,
        name: s(d.CreatorName),
        email: s(d.CreatorEmail).toLowerCase(),
        dept: s(d.CreatorDeptName),
        step: d.CurrentStepNo ?? null,
      };
      const formId = s(d.FormID);
      if (formId === "VacationCancel") {
        const c = cancelByDoc.get(docId);
        if (!c) continue;
        const target = formByDoc.get(s(c.TargetDocID));
        items.push({ ...who, kind: "cancel", targetDocId: s(c.TargetDocID),
          type: s(c.CancelVacationTypeName) || s(target?.TypeName), half: s(target?.HalfType) || null,
          start: c.CancelStartDate ?? null, end: c.CancelEndDate ?? null, days: c.CancelMinus ?? null });
      } else if (/^Vacation/.test(formId)) {
        const f = formByDoc.get(docId);
        if (!f || s(f.CancelYN).toUpperCase() === "Y") continue;
        items.push({ ...who, kind: "request", type: s(f.TypeName), half: s(f.HalfType) || null,
          start: f.StartDate ?? null, end: f.EndDate ?? f.StartDate ?? null, days: f.MinusDay ?? null });
      }
    }
    post({ kind: "pending", items });
    diag("pending", { request: items.filter((i) => i.kind === "request").length, cancel: items.filter((i) => i.kind === "cancel").length });
    return true;
  }

  // The app's own requests carry the signed-in user's token: read the account (upn) from its
  // payload so the user's own balance is found without opening the leave screen. Only the claim
  // is read; the token itself is not stored or sent anywhere.
  function learnEmailFromHeaders(headers) {
    if (ownEmail || !headers) return;
    try {
      const auth = Object.entries(headers).find(([k]) => k.toLowerCase() === "authorization")?.[1];
      const jwt = String(auth ?? "").replace(/^Bearer\s+/i, "").split(".")[1];
      if (!jwt) return;
      const b64 = jwt.replace(/-/g, "+").replace(/_/g, "/").padEnd(Math.ceil(jwt.length / 4) * 4, "=");
      const bin = atob(b64);
      const claims = JSON.parse(new TextDecoder().decode(Uint8Array.from(bin, (c) => c.charCodeAt(0))));
      const email = [claims.upn, claims.preferred_username, claims.email, claims.unique_name]
        .find((v) => typeof v === "string" && /^[^@\s]+@[^@\s]+$/.test(v));
      if (!email) { diag("me", { from: "token", found: false }); return; }
      ownEmail = email.toLowerCase();
      post({ kind: "me", email: ownEmail });
      diag("me", { from: "token", found: true });
    } catch {
      diag("me", { from: "token", found: false });
    }
  }

  function learnEmail(url) {
    try {
      const f = new URL(url, location.href).searchParams.get("$filter") || "";
      const m = f.match(/UserEmail eq '([^']+)'/i);
      if (m && m[1].toLowerCase() !== ownEmail) {
        ownEmail = m[1].toLowerCase();
        post({ kind: "me", email: ownEmail });
      }
    } catch {}
  }

  const origOpen = XMLHttpRequest.prototype.open;
  XMLHttpRequest.prototype.open = function (method, url) {
    this.__vbUrl = String(url);
    if (CONNECTOR_RE.test(this.__vbUrl)) learnEmail(this.__vbUrl);
    return origOpen.apply(this, arguments);
  };
  const origSend = XMLHttpRequest.prototype.send;
  XMLHttpRequest.prototype.send = function () {
    const url = this.__vbUrl;
    if (url && CONNECTOR_RE.test(url)) {
      this.addEventListener("load", () => {
        try {
          diag("request", { via: "xhr", items: ITEMS_RE.test(url), status: this.status });
          if (this.__vbReplay || !ITEMS_RE.test(url) || this.status < 200 || this.status >= 300) return;
          // first successful list request from the app: use it as the template for the refresh
          if (/\/apis\/sharepointonline\//i.test(url) && this.__vbHeaders) {
            lastTemplate = { url, headers: this.__vbHeaders };
            if (!replayed) {
              const headers = this.__vbHeaders;
              setTimeout(() => replay(url, headers), 0);
            }
          }
          readXhrBody(this)
            .then(({ body, meta }) => handleResponse(url, body, "xhr", meta))
            .catch((err) => diag("parsed", { via: "xhr", ok: false, error: String(err).slice(0, 200) }));
        } catch (err) {
          diag("parsed", { via: "xhr", ok: false, error: String(err).slice(0, 200) });
        }
      });
    }
    return origSend.apply(this, arguments);
  };

  /* ---------- 2) Web Worker 메시지 읽기 ---------- */

  // 메시지 안을 훑어서 휴가/공휴일 항목 배열과, 같이 들어있는 리스트 URL을 찾습니다.
  function sniff(data, via) {
    const arrays = [];
    const urls = [];
    let budget = 20000;

    function walk(node, depth) {
      if (budget-- <= 0 || node == null || depth > 10) return;
      if (typeof node === "string") {
        if (node.length < 4096 && ITEMS_RE.test(node)) urls.push(node);
        else if (node.length < 20_000_000 && hasMarker(node)) {
          const parsed = parse(node);
          if (parsed) walk(parsed, depth + 1);
        }
        return;
      }
      if (typeof node !== "object") return;
      if (node instanceof ArrayBuffer || ArrayBuffer.isView(node)) {
        try {
          const text = new TextDecoder().decode(node);
          if (hasMarker(text)) walk(parse(text), depth + 1);
        } catch {}
        return;
      }
      if (Array.isArray(node)) {
        if (node.length && kindOf(node[0])) { arrays.push(node); return; }
        for (const v of node) walk(v, depth + 1);
        return;
      }
      for (const k in node) {
        let v;
        try { v = node[k]; } catch { continue; }
        walk(v, depth + 1);
      }
    }

    try { walk(data, 0); } catch {}
    if (!arrays.length) return;
    const url = urls.length === 1 ? urls[0] : null;
    for (const arr of arrays) emit(arr, url, false, via);
  }

  function wrapWorker(name) {
    const Orig = window[name];
    if (!Orig) return;
    window[name] = new Proxy(Orig, {
      construct(target, args, newTarget) {
        const w = Reflect.construct(target, args, newTarget);
        try {
          const raw = String(args[0] ?? "");
          diag("worker", { name, url: raw.startsWith("blob:") ? "blob" : raw.split("?")[0].slice(0, 200) });
          const port = name === "SharedWorker" ? w.port : w;
          port.addEventListener("message", (ev) => sniff(ev.data, name));
        } catch {}
        return w;
      },
    });
  }
  wrapWorker("Worker");
  wrapWorker("SharedWorker");

  // 다른 프레임에서 오는 메시지에도 데이터가 실려 있을 수 있습니다.
  window.addEventListener("message", (ev) => {
    // own email saved by the extension (sent by relay.js on page load)
    if (ev.source === window && ev.data && ev.data.__vacationBoardCfg) {
      if (!ownEmail && typeof ev.data.email === "string") ownEmail = ev.data.email.toLowerCase();
      return;
    }
    // refresh requested by the extension for this already-open tab (sent by relay.js)
    if (ev.source === window && ev.data && ev.data.__vacationBoardCmd === "replay") {
      if (lastTemplate) replay(lastTemplate.url, lastTemplate.headers, true);
      else post({ kind: "refresh-done", ok: 0, total: 0, reason: "no-template" });
      return;
    }
    if (ev.data && ev.data.__vacationBoard) return;
    if (ev.source === window) return;
    sniff(ev.data, "frame-message");
  });

  diag("hello", { path: location.pathname.slice(0, 120) });
})();
