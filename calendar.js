// 확장 저장소에 모인 휴가 데이터를 월간 캘린더로 그립니다. (빌드 도구 없는 순수 JS)
(() => {
  const POWERAPPS_URL =
    "https://apps.powerapps.com/play/e/default-fc6c5276-13d7-46c6-a396-d18ca58b5ad9/a/d46f58f0-e3d2-4138-b41d-bad3e0ba351b";
  const WEEKDAYS = ["월", "화", "수", "목", "금"];
  const DAY_NAMES = ["일", "월", "화", "수", "목", "금", "토"];
  const TYPE_COLORS = [
    ["반반차", "#E8590C"], ["반차", "#2F9E44"], ["근속", "#7A4FD0"],
    ["공가", "#C27C0E"], ["경조", "#C2456B"], ["연차", "#2F64D6"],
  ];

  /* ---------- 테마 ----------
     "system" follows the browser/OS; "light"/"dark" are forced via data-theme on <html>.
     Applied before the first render so the page does not flash in the wrong palette. */
  const THEMES = ["system", "light", "dark"];
  const THEME_LABELS = { system: "시스템 설정", light: "라이트", dark: "다크" };
  function loadTheme() {
    try { const t = localStorage.getItem("vb.theme"); return THEMES.includes(t) ? t : "system"; } catch { return "system"; }
  }
  function applyTheme(theme) {
    if (theme === "system") delete document.documentElement.dataset.theme;
    else document.documentElement.dataset.theme = theme;
  }
  let theme = loadTheme();
  applyTheme(theme);

  /* ---------- 데이터 정규화 ---------- */

  // SharePoint 커넥터는 선택 필드를 {Value: "..."} 객체로 줄 때가 있습니다.
  function val(v) {
    if (v == null) return "";
    if (typeof v === "object") return String(v.Value ?? v.DisplayName ?? v.Title ?? "").trim();
    return String(v).trim();
  }

  function toKstDate(v) {
    const s = val(v);
    if (!s) return null;
    if (/^\d{4}-\d{2}-\d{2}$/.test(s)) return s;
    const d = new Date(s);
    if (Number.isNaN(d.getTime())) return s.slice(0, 10);
    return new Date(d.getTime() + 9 * 3600e3).toISOString().slice(0, 10);
  }

  /* ---------- 법정공휴일 (holidays-kr) ----------
     { "2027": { "2027-01-01": ["1월 1일"], ... }, ... }
     Downloaded about once a day and kept in storage. */
  const HOLIDAYS_URL = "https://holidays.hyunbin.page/basic.json";

  function isHolidayData(data) {
    const isObject = (v) => v != null && typeof v === "object" && !Array.isArray(v);
    return isObject(data) && Object.keys(data).length > 0 && Object.entries(data).every(([year, days]) =>
      /^\d{4}$/.test(year) && isObject(days) && Object.entries(days).every(([date, names]) =>
        /^\d{4}-\d{2}-\d{2}$/.test(date) && Array.isArray(names) && names.length > 0 && names.every((n) => typeof n === "string")));
  }

  /* ---------- 업데이트 확인 ----------
     The version in manifest.json on GitHub's main branch is the latest release. */
  const REPO_URL = "https://github.com/jeonginwoo/vacation-ext";
  const LATEST_MANIFEST_URL = "https://raw.githubusercontent.com/jeonginwoo/vacation-ext/main/manifest.json";
  const isVersion = (v) => typeof v === "string" && /^\d+(\.\d+){0,3}$/.test(v);

  function isNewer(latest, current) {
    const a = latest.split(".").map(Number);
    const b = current.split(".").map(Number);
    for (let i = 0; i < 4; i++) {
      if ((a[i] ?? 0) !== (b[i] ?? 0)) return (a[i] ?? 0) > (b[i] ?? 0);
    }
    return false;
  }

  /* ---------- 하루에 한 번 내려받기 ----------
     Kept in storage as { data, at }. On failure the saved copy stays and the next open tries again. */
  const DOWNLOAD_STALE_MS = 24 * 60 * 60_000;

  async function downloadDaily(key, url, isValid) {
    try {
      const saved = (await chrome.storage.local.get(key))[key];
      if (saved && Date.now() - saved.at < DOWNLOAD_STALE_MS) return;
      const res = await fetch(url, {
        cache: "no-cache", credentials: "omit", referrerPolicy: "no-referrer", signal: AbortSignal.timeout(15_000),
      });
      if (!res.ok) throw new Error(`HTTP ${res.status}`);
      const data = await res.json();
      if (!isValid(data)) throw new Error("unexpected format");
      await chrome.storage.local.set({ [key]: { data, at: Date.now() } });
    } catch (err) {
      console.warn(`${key}:`, err);
    }
  }

  function refreshDownloads() {
    downloadDaily("publicHolidays", HOLIDAYS_URL, isHolidayData);
    downloadDaily("latestManifest", LATEST_MANIFEST_URL, (m) => isVersion(m?.version));
  }

  // 결재 상태: approved(최종 승인, 휴가 이력 리스트), pending(신청 결재중), cancel(취소 결재중)
  const STATUS_LABEL = { pending: "결재중", cancel: "취소 결재중" };

  // start~end(KST 날짜) 중 평일이면서 공휴일이 아닌 날
  function businessDays(start, end, holidays) {
    const out = [];
    for (let cur = start, i = 0; cur <= end && i < 120; cur = addDays(cur, 1), i++) {
      const dow = new Date(cur + "T00:00:00").getDay();
      if (dow !== 0 && dow !== 6 && !holidays.has(cur)) out.push(cur);
    }
    return out;
  }

  function normalize(store, publicHolidays) {
    const entries = [];
    for (const [key, r] of Object.entries(store.vacations ?? {})) {
      const name = val(r.UserName);
      const date = toKstDate(r.UseDate);
      if (!name || !date) continue;
      if (val(r.CancelYN).toUpperCase() === "Y" || r.CancelYN === true) continue;
      entries.push({
        id: key,
        name,
        dept: val(r.UserDeptName),
        email: val(r.UserEmail).toLowerCase(),
        type: val(r.TypeName) || "기타",
        half: val(r.HalfName) || null,
        date,
        period: val(r.Period),
        status: "approved",
      });
    }

    const holidays = new Map();
    for (const r of Object.values(store.holidays ?? {})) {
      const date = toKstDate(r.HolidayDate);
      if (!date) continue;
      const list = holidays.get(date) ?? [];
      const name = val(r.Title) || val(r.HolidayType);
      if (!list.some((h) => h.name === name)) list.push({ name, type: val(r.HolidayType) });
      holidays.set(date, list);
    }
    // 법정공휴일이 아닌 날은 회사 휴일(공동연차 등)로 따로 표시.
    // 그 해 법정공휴일 데이터가 아직 없으면 구분할 수 없으므로 공휴일로 둠
    for (const [date, list] of holidays) {
      const days = publicHolidays[date.slice(0, 4)];
      if (days && !days[date]) for (const x of list) x.company = true;
    }
    // 회사 리스트에 없는 날짜는 법정공휴일(holidays-kr)로 채움. 같은 날짜는 회사 리스트의 이름을 씀
    for (const days of Object.values(publicHolidays)) {
      for (const [date, names] of Object.entries(days)) {
        if (!holidays.has(date)) holidays.set(date, names.map((name) => ({ name, type: "공휴일" })));
      }
    }

    // 결재 진행 중인 신청 / 취소 (결재 문서 리스트에서 수집)
    const approvedAt = new Map(); // "email|date" -> approved entries
    for (const e of entries) {
      const k = `${e.email}|${e.date}`;
      approvedAt.set(k, [...(approvedAt.get(k) ?? []), e]);
    }
    for (const p of store.pending?.items ?? []) {
      const start = toKstDate(p.start);
      const end = toKstDate(p.end) ?? start;
      const name = val(p.name);
      if (!start || !name) continue;
      const email = val(p.email).toLowerCase();
      const type = val(p.type) || "기타";
      const half = val(p.half) || null;
      const period = start === end ? start : `${start} ~ ${end}`;
      for (const date of businessDays(start, end, holidays)) {
        const same = approvedAt.get(`${email}|${date}`) ?? [];
        if (p.kind === "cancel") {
          // 취소하려는 승인 휴가를 '취소 결재중'으로 표시; 이력에 없으면 취소 건만 따로 표시
          const hit = same.filter((e) => e.type === type || !type || type === "기타");
          for (const e of (hit.length ? hit : same)) e.status = "cancel";
          if (same.length) continue;
          entries.push({ id: `cancel:${p.docId}:${date}`, name, dept: val(p.dept), email, type, half, date, period, status: "cancel" });
        } else {
          // 방금 최종 승인되어 이미 이력에 들어온 건은 중복 표시하지 않음
          if (same.some((e) => e.type === type && (e.half ?? null) === half)) continue;
          entries.push({ id: `pending:${p.docId}:${date}`, name, dept: val(p.dept), email, type, half, date, period, status: "pending" });
        }
      }
    }
    entries.sort((a, b) => a.date.localeCompare(b.date) || a.name.localeCompare(b.name, "ko"));
    return { entries, holidays, updatedAt: store.updatedAt ?? null };
  }

  /* ---------- 날짜 유틸 ---------- */

  function ymd(d) {
    return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, "0")}-${String(d.getDate()).padStart(2, "0")}`;
  }

  function monthGrid(year, month, withWeekend) {
    const first = new Date(year, month, 1);
    const last = new Date(year, month + 1, 0);
    // 주말을 보이면 일요일부터 토요일까지, 숨기면 월요일부터 (토·일은 아래에서 잘라냄)
    const start = withWeekend
      ? new Date(year, month, 1 - first.getDay())
      : new Date(year, month, 1 - ((first.getDay() + 6) % 7));
    const end = withWeekend
      ? new Date(year, month + 1, 6 - last.getDay())
      : new Date(year, month + 1, (7 - last.getDay()) % 7);
    const weeks = [];
    for (const d = new Date(start); d <= end; d.setDate(d.getDate() + 1)) {
      if (!weeks.length || weeks[weeks.length - 1].length === 7) weeks.push([]);
      weeks[weeks.length - 1].push(new Date(d));
    }
    // 주말을 숨기면 토·일은 빼고, (보이는) 날짜 중 이번 달 날짜가 하나도 없는 주는 제외
    return weeks
      .map((w) => (withWeekend ? w : w.slice(0, 5)))
      .filter((w) => w.some((d) => d.getMonth() === month));
  }

  const GAP_COLOR = "#9CA3AF"; // 일정 사이에 낀 공휴일 조각

  // 이름·부서 검색: 대소문자 구분 없이 부분 일치
  function matchesQuery(q, ...fields) {
    if (!q) return true;
    const needle = q.toLowerCase();
    return fields.some((f) => (f ?? "").toLowerCase().includes(needle));
  }

  function typeColor(type) {
    return (TYPE_COLORS.find(([k]) => type.includes(k)) ?? [null, "#6B7280"])[1];
  }

  function entryLabel(e) {
    return e.half ? `${e.half} ${e.type}` : e.type;
  }

  // 하루를 시간축 0~1로 보고 휴가가 차지하는 구간: 반반차는 1/4, 반차는 1/2, 그 외(연차·공가 등)는 하루 전체
  function dayRange(e) {
    const part = e.type.includes("반반차") ? 0.25 : e.type.includes("반차") ? 0.5 : 1;
    if (part === 1) return [0, 1];
    if (e.half?.includes("오후")) return [1 - part, 1];
    if (e.half?.includes("오전")) return [0, part];
    return [0, 1]; // 오전/오후 정보가 없으면 하루 전체
  }

  // 주말이면 다음 월요일로
  function toWeekday(dateStr) {
    const d = new Date(dateStr + "T00:00:00");
    const dow = d.getDay();
    if (dow === 6) d.setDate(d.getDate() + 2);
    if (dow === 0) d.setDate(d.getDate() + 1);
    return ymd(d);
  }

  /* ---------- DOM 헬퍼 (데이터는 항상 textContent로 넣습니다) ---------- */

  function h(tag, props, ...children) {
    const el = document.createElement(tag);
    for (const [k, v] of Object.entries(props ?? {})) {
      if (v == null || v === false) continue;
      if (k === "class") el.className = v;
      else if (k === "style") for (const [sk, sv] of Object.entries(v)) el.style.setProperty(sk, sv);
      else if (k.startsWith("on")) el.addEventListener(k.slice(2), v);
      else el.setAttribute(k, v === true ? "" : v);
    }
    for (const c of children.flat()) {
      if (c == null || c === false) continue;
      el.append(c instanceof Node ? c : document.createTextNode(String(c)));
    }
    return el;
  }

  // inline icons for small buttons (constant markup)
  const ICONS = {
    close: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" aria-hidden="true"><path d="M6 6l12 12M18 6L6 18"/></svg>',
    refresh: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M20 12a8 8 0 1 1-2.34-5.66"/><path d="M20 4v5h-5"/></svg>',
    prev: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M15 6l-6 6 6 6"/></svg>',
    next: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M9 6l6 6-6 6"/></svg>',
    trash: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M4 7h16"/><path d="M9 7V5a1 1 0 0 1 1-1h4a1 1 0 0 1 1 1v2"/><path d="M6 7l1 12a2 2 0 0 0 2 2h6a2 2 0 0 0 2-2l1-12"/><path d="M10 11v6"/><path d="M14 11v6"/></svg>',
    system: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><circle cx="12" cy="12" r="8"/><path d="M12 4a8 8 0 0 1 0 16z" fill="currentColor"/></svg>',
    light: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" aria-hidden="true"><circle cx="12" cy="12" r="4"/><path d="M12 3v2M12 19v2M3 12h2M19 12h2M5.6 5.6l1.4 1.4M17 17l1.4 1.4M5.6 18.4L7 17M17 7l1.4-1.4"/></svg>',
    dark: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M20 14.5A8 8 0 1 1 9.5 4a6.5 6.5 0 0 0 10.5 10.5z"/></svg>',
    search: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" aria-hidden="true"><circle cx="11" cy="11" r="6.5"/><path d="M16 16l4.5 4.5"/></svg>',
  };
  function iconButton(icon, tip, props = {}) {
    const btn = h("button", { type: "button", class: `icon-btn ${props.class ?? ""}`.trim(), "aria-label": tip, "data-tip": tip,
      disabled: props.disabled, onclick: props.onclick });
    btn.innerHTML = ICONS[icon];
    return btn;
  }

  /* ---------- 상태 ---------- */

  const now = new Date();
  const today = ymd(now);
  const showWeekend = loadShowWeekend();
  const state = {
    year: now.getFullYear(),
    month: now.getMonth(),
    selected: showWeekend ? today : toWeekday(today),
    pick: null,            // 막대를 눌러 고른 일정 (`이름|부서|시작일`); 그 일정의 날짜 전체를 강조
    query: "",
    depts: new Set(loadDepts()),
    hiddenTypes: new Set(),
    showPending: loadShowPending(), // 결재 진행 중인 신청·취소도 표시
    showWeekend,           // 토·일 열도 표시
    expanded: new Map(),   // org-tree node open state (code -> bool); default when absent
    org: null,             // { company, nodes, byCode, children, roots, byName }
    data: { entries: [], holidays: new Map(), updatedAt: null },
    refresh: null,
    balance: null,          // own leave balance { annual, longService }
    diag: null,
  };

  // 선택한 부서는 다음에 열 때도 유지
  function loadDepts() {
    try { return JSON.parse(localStorage.getItem("vb.depts") || "[]"); } catch { return []; }
  }
  function loadShowPending() {
    try { return localStorage.getItem("vb.showPending") !== "0"; } catch { return true; }
  }
  function loadShowWeekend() {
    try { return localStorage.getItem("vb.showWeekend") === "1"; } catch { return false; }
  }
  function saveShowWeekend() {
    try { localStorage.setItem("vb.showWeekend", state.showWeekend ? "1" : "0"); } catch {}
  }
  function saveShowPending() {
    try { localStorage.setItem("vb.showPending", state.showPending ? "1" : "0"); } catch {}
  }

  function saveDepts() {
    try { localStorage.setItem("vb.depts", JSON.stringify([...state.depts])); } catch {}
  }

  function move(delta) {
    const d = new Date(state.year, state.month + delta, 1);
    state.year = d.getFullYear();
    state.month = d.getMonth();
    render();
  }

  /* ---------- 연속 일정 묶기 ---------- */

  /* ---------- org chart ---------- */

  function buildOrg(raw) {
    if (!raw?.nodes?.length) return null;
    const nodes = [...raw.nodes].sort((a, b) => a.order - b.order);
    const byCode = new Map(nodes.map((n) => [n.code, n]));
    const children = new Map();
    const roots = [];
    for (const n of nodes) {
      if (n.parent && byCode.has(n.parent)) {
        const list = children.get(n.parent) ?? [];
        list.push(n);
        children.set(n.parent, list);
      } else roots.push(n);
    }
    const byName = new Map();
    for (const n of nodes) {
      const list = byName.get(n.name) ?? [];
      list.push(n);
      byName.set(n.name, list);
    }
    return { company: raw.company, updatedAt: raw.updatedAt, diag: raw.diag, nodes, byCode, children, roots, byName };
  }

  function depthOf(org, node) {
    let d = 0, cur = node;
    while (cur.parent && org.byCode.has(cur.parent)) { d++; cur = org.byCode.get(cur.parent); }
    return d;
  }

  // node name plus every sub-department name
  function subtreeNames(org, node, out = new Set()) {
    out.add(node.name);
    for (const c of org.children.get(node.code) ?? []) subtreeNames(org, c, out);
    return out;
  }

  // selected departments (incl. parent units) -> actual department names to filter by
  function effectiveDepts(org, selected) {
    if (!org) return selected;
    const out = new Set();
    for (const name of selected) {
      const nodes = org.byName.get(name);
      if (nodes) for (const n of nodes) subtreeNames(org, n, out);
      else out.add(name);
    }
    return out;
  }

  function ancestorSelected(org, node, sel = state.depts) {
    let cur = node;
    while (cur.parent && org.byCode.has(cur.parent)) {
      cur = org.byCode.get(cur.parent);
      if (sel.has(cur.name)) return true;
    }
    return false;
  }

  // toggle a department in a selection set; selecting a parent unit drops sub-departments
  // that were picked individually
  function toggleIn(sel, name) {
    if (sel.has(name)) { sel.delete(name); return; }
    sel.add(name);
    const org = state.org;
    if (org) for (const n of org.byName.get(name) ?? []) {
      for (const sub of subtreeNames(org, n)) if (sub !== name) sel.delete(sub);
    }
  }

  function toggleDept(name) {
    toggleIn(state.depts, name);
    saveDepts();
    render();
  }

  // department tree with this month's number of people on leave per node (subtree, unique names)
  // sel / onToggle / rerender let the leave status popup reuse the same tree with its own selection
  function renderOrgTree(org, peopleByDept, { sel = state.depts, onToggle = toggleDept, rerender = render } = {}) {
    const countCache = new Map();
    const countFor = (node) => {
      if (countCache.has(node.code)) return countCache.get(node.code);
      const people = new Set();
      for (const name of subtreeNames(org, node)) for (const p of peopleByDept.get(name) ?? []) people.add(p);
      countCache.set(node.code, people.size);
      return people.size;
    };

    const renderNode = (node) => {
      const kids = org.children.get(node.code) ?? [];
      const depth = depthOf(org, node);
      const open = state.expanded.has(node.code) ? state.expanded.get(node.code) : depth < 2;
      const selected = sel.has(node.name);
      const implied = !selected && ancestorSelected(org, node, sel);
      const count = countFor(node);
      return h("li", { class: "org-node", role: "treeitem", "aria-expanded": kids.length ? String(open) : null },
        h("div", { class: ["org-row", selected && "selected", implied && "implied"].filter(Boolean).join(" ") },
          kids.length
            ? h("button", {
                type: "button", class: "org-caret", "aria-label": open ? "접기" : "펼치기",
                onclick: () => { state.expanded.set(node.code, !open); rerender(); },
              }, open ? "▾" : "▸")
            : h("span", { class: "org-caret-space" }),
          h("button", {
            type: "button", class: "org-name",
            "aria-pressed": String(selected || implied),
            disabled: implied,
            title: implied ? "상위 부서가 선택되어 함께 표시 중입니다" : null,
            onclick: () => onToggle(node.name),
          },
            h("span", { class: "org-check" }),
            h("span", { class: "org-label" }, node.name),
            count ? h("span", { class: "org-count" }, count) : null),
        ),
        kids.length && open ? h("ul", { role: "group" }, kids.map(renderNode)) : null,
      );
    };

    return h("ul", { class: "org-tree", role: "tree", "aria-label": "조직도" }, org.roots.map(renderNode));
  }

  const MAX_LANES = Infinity; // show every lane, never collapse into "N more"
  const pickKey = (sp) => `${sp.name}|${sp.dept}|${sp.status}|${sp.start}`;

  function addDays(dateStr, n) {
    const d = new Date(dateStr + "T00:00:00");
    d.setDate(d.getDate() + n);
    return ymd(d);
  }

  // 다음 영업일 (주말·공휴일 건너뜀)
  function nextBusinessDay(dateStr, holidays) {
    let cur = addDays(dateStr, 1);
    for (let i = 0; i < 14; i++) {
      const dow = new Date(cur + "T00:00:00").getDay();
      if (dow !== 0 && dow !== 6 && !holidays.has(cur)) return cur;
      cur = addDays(cur, 1);
    }
    return cur;
  }

  // 같은 사람의 휴가가 시간상으로 이어지면(전날이 하루 끝까지, 다음 영업일이 하루 시작부터) 하나의 일정으로 묶습니다.
  // 예: 오후 반차 → 연차 → 오전 반차. 구분이 달라도 이어지며, 막대는 날마다 실제 쓴 시간대만 칠합니다.
  function buildSpans(list, holidays) {
    const groups = new Map();
    for (const e of list) {
      const key = `${e.name}|${e.dept}|${e.status}`; // 결재 상태가 다르면 다른 일정
      const byDay = groups.get(key) ?? new Map();
      const parts = byDay.get(e.date) ?? [];
      const [f0, f1] = dayRange(e);
      parts.push({ e, f0, f1 });
      byDay.set(e.date, parts);
      groups.set(key, byDay);
    }
    // 같은 날 오전(또는 오후)에 반반차를 두 번 쓰면 합쳐서 반나절(1/2)로 칠함
    for (const byDay of groups.values()) for (const parts of byDay.values()) {
      const quarters = parts.filter((p) => p.f1 - p.f0 === 0.25);
      for (const p of quarters) {
        if (quarters.filter((q) => q.e.half === p.e.half).length < 2) continue;
        if (p.e.half.includes("오후")) p.f0 = 0.5; else p.f1 = 0.5;
      }
    }
    const spans = [];
    for (const byDay of groups.values()) {
      let cur = null;
      for (const date of [...byDay.keys()].sort()) {
        // 칠해져 보이는 색의 왼쪽→오른쪽 순서(시간대의 가운데 기준): 오전 반차 · 공가, 공가 · 오후 반차
        const parts = byDay.get(date).sort((x, y) => (x.f0 + x.f1) - (y.f0 + y.f1));
        const startsAt = Math.min(...parts.map((p) => p.f0));
        const endsAt = Math.max(...parts.map((p) => p.f1));
        if (cur && cur.endsAt === 1 && startsAt === 0 && nextBusinessDay(cur.end, holidays) === date) {
          cur.end = date;
          cur.days.set(date, parts);
          cur.endsAt = endsAt;
        } else {
          const e = parts[0].e;
          cur = { name: e.name, dept: e.dept, status: e.status, start: date, end: date, days: new Map([[date, parts]]), endsAt };
          spans.push(cur);
        }
      }
    }
    // 한 일정 안에서 같은 성격(구분이 같음, 오전/오후는 무시)의 휴가가 이어지는 부분을 run으로 나눕니다.
    // 예: 오후 반차 → 연차 3일 → 오전 반차 는 run 3개. 사이에 낀 공휴일은 run을 끊지 않습니다.
    // 막대는 run마다 테두리 색을 따로 씁니다.
    const isPart = (t) => t.includes("반차");
    for (const [i, sp] of spans.entries()) {
      sp.id = i;
      sp.count = sp.days.size;
      sp.runOf = new Map();
      const runs = [];
      let run = null;
      for (const [date, parts] of [...sp.days].sort((a, b) => a[0].localeCompare(b[0]))) {
        const cat = [...new Set(parts.map((p) => p.e.type))].sort().join("|");
        if (run?.cat !== cat) runs.push(run = { cat, start: date, parts: [], count: 0 });
        run.parts.push(...parts);
        run.count += 1;
        run.end = date;
        sp.runOf.set(date, run);
      }
      for (const r of runs) {
        // 한 run에 구분이 섞였으면(같은 날 반차+반반차 등) 가장 많이 쓴 구분의 색, 같으면 종일 휴가 색 우선
        // 반차·반반차도 같은 구분이 시간상 이어지면(오전→오후, 오후→다음 날 오전, 같은 시간대 두 번) 하나로 묶어 일수를 합침
        const chains = new Map(); // 구분 -> 마지막 묶음
        for (const p of r.parts) {
          if (p.f1 - p.f0 === 1) continue;
          let c = chains.get(p.e.type);
          const same = c && c.end.e.date === p.e.date;
          const repeat = same && c.end.f0 === p.f0 && c.end.f1 === p.f1;
          const joined = c && (same ? c.end.f1 === p.f0 : c.end.f1 === 1 && p.f0 === 0);
          if (!repeat && !joined) chains.set(p.e.type, c = { days: 0, single: true });
          else c.single = false;
          if (!repeat) c.days += p.f1 - p.f0;
          c.end = p;
          p.chain = c;
        }
        const amount = new Map();
        for (const p of r.parts) {
          const [f0, f1] = dayRange(p.e); // 합쳐서 넓힌 구간이 아니라 한 건씩의 양
          amount.set(p.e.type, (amount.get(p.e.type) ?? 0) + f1 - f0);
        }
        r.type = [...amount].sort((x, y) => y[1] - x[1] || isPart(x[0]) - isPart(y[0]))[0][0];
      }
    }
    // 긴 일정이 위로 오도록
    return spans.sort((a, b) => a.start.localeCompare(b.start) || b.count - a.count || a.name.localeCompare(b.name, "ko"));
  }

  // 막대 칠하기: 막대가 걸친 날마다 실제 쓴 시간대(f0~f1)만 그 구분의 색으로 칠합니다.
  // 시간대 위치는 막대가 아니라 날짜 칸 기준(막대 여백 ml/mr 보정)이라, 이어지는 막대든 아니든 반차 경계가 같은 줄에 맞습니다.
  // 여백 쪽으로 막대를 벗어난 위치는 그려지지 않습니다.
  // - background: 막대 배경 그라디언트
  // - overs: 막대 색(run.type)과 다른 반차·반반차(공가와 겹친 오전 반차 등). 테두리까지 그 색이 되도록 막대 위에 덮는 조각
  // - labels: 구분 문구. 각 색 구간의 오른쪽 끝에 맞춰 적음. 반차·반반차는 이어지는 묶음마다 한 번(여러 건이면 합친 일수도),
  //   종일 휴가는 run이 끝나는 조각(isLast)의 마지막 날에 한 번만(이틀 이상이면 일수도)
  // - nameBg: 이름이 놓이는 막대 맨 앞의 색 (이름이 문구와 겹칠 때 이름 둘레를 이 색으로 비움)
  function paintBar(sp, run, dates, ml, mr, isLast) {
    const n = dates.length;
    const at = (i, f) => `(${i + f} * (100% + ${ml + mr}px) / ${n} - ${ml}px)`;
    const fill = (type) => `color-mix(in srgb, ${typeColor(type)} var(--fill-mix), var(--surface))`;
    const isFull = (p) => p.f1 - p.f0 === 1;
    const stops = [], overs = [], labels = [];
    // 같은 날 같은 시간대의 같은 휴가가 여러 건이면 한 번만 그림 (글자·테두리가 겹쳐 진해지지 않게)
    const partsOf = (date) => [...new Map((sp.days.get(date) ?? []).map((p) => [`${p.e.type}|${p.f0}|${p.f1}`, p])).values()];
    const short = (type) => type.replace("반반차", "반반"); // 좁은 막대에 맞춰 줄여 적음
    // 문구의 오른쪽 위치: 구간 끝에서 6px 안쪽. 하루의 끝이면 막대 여백(6px)만큼 더 들여,
    // 막대가 다음 날로 이어지든 아니든 칸 안에서 같은 자리에 오게 함
    const fromRight = (i, f) => `(100% - ${at(i, f)} + ${f === 1 ? 12 : 6}px)`;
    const chainText = (p) => short(p.e.type) + (p.chain.single ? "" : ` ${p.chain.days}일`);
    const textEm = (t) => [...t].reduce((w, ch) => w + (/[가-힣]/.test(ch) ? 1 : 0.6), 0); // 문구의 대략적인 너비
    // 묶음마다 이 조각에서 마지막으로 나오는 구간 (문구를 적을 자리)
    const chainEnd = new Map();
    for (const date of dates) for (const p of partsOf(date)) if (p.chain) chainEnd.set(p.chain, p);
    const label = (type, text, right) => labels.push(h("span", { class: "chip-type", style: { "--type-color": typeColor(type), right } }, text));
    dates.forEach((date, i) => {
      const parts = partsOf(date);
      const late = parts.find((p) => !isFull(p) && p.f1 === 1); // 종일 휴가의 뒤쪽을 덮는 오후 반차·반반차
      for (const p of parts) {
        if (!isFull(p)) {
          // 묶음이 다음 조각으로 이어지면 이번 주의 마지막 조각에만 적음
          const ends = p.chain.end.e.date === date && p.chain.end.f1 === p.f1;
          if (chainEnd.get(p.chain) === p && (ends || isLast)) label(p.e.type, chainText(p), `calc${fromRight(i, p.f1)}`);
          continue;
        }
        if (!isLast || i !== n - 1) continue;
        const days = new Set(run.parts.filter((x) => isFull(x) && x.e.type === p.e.type).map((x) => x.e.date)).size;
        // 뒤 구간이 좁아 그 문구가 넘어오면 겹치지 않게 더 왼쪽으로
        const right = late
          ? `max(${fromRight(i, late.f0)}, ${fromRight(i, 1)} + ${textEm(chainText(late))}em + 4px)`
          : `calc${fromRight(i, 1)}`;
        label(p.e.type, days > 1 ? `${p.e.type} ${days}일` : p.e.type, right);
      }
    });
    const head = [...(sp.days.get(dates[0]) ?? [])].filter((p) => p.f0 === 0).sort((x, y) => x.f1 - y.f1)[0];
    dates.forEach((date, i) => {
      for (const p of partsOf(date)) {
        const a = at(i, p.f0), b = at(i, p.f1);
        if (p.e.type !== run.type && !isFull(p)) {
          overs.push(h("span", {
            class: "bar-over",
            style: { "--type-color": typeColor(p.e.type), "clip-path": `inset(0 calc(100% - ${b}) 0 calc${a})` },
          }));
          continue;
        }
        const c = fill(p.e.type);
        stops.push(`transparent calc${a}`, `${c} calc${a}`, `${c} calc${b}`, `transparent calc${b}`);
      }
    });
    return { background: stops.length ? `linear-gradient(to right, ${stops.join(", ")})` : "none", overs, labels, nameBg: head ? fill(head.e.type) : "var(--surface)" };
  }

  // 휴가자 수: 같은 날 반차·반반차를 나눠 쓴 사람도 한 명으로
  const countPeople = (list) => new Set(list.map((e) => `${e.name}|${e.dept}`)).size;

  function renderWeek(week, spans, byDate, holidays) {
    const keys = week.map(ymd);
    const first = keys[0], last = keys[keys.length - 1];

    // 이번 주에 걸치는 구간만 잘라서 열 위치 계산
    const segs = [];
    for (const sp of spans) {
      if (sp.end < first || sp.start > last) continue;
      let s = keys.findIndex((k) => k >= sp.start);
      let e = -1;
      for (let i = keys.length - 1; i >= 0; i--) if (keys[i] <= sp.end) { e = i; break; }
      if (s < 0 || e < s) continue;
      segs.push({ sp, s, e, contL: sp.start < keys[s], contR: sp.end > keys[e] });
    }
    segs.sort((a, b) => a.s - b.s || (b.e - b.s) - (a.e - a.s));

    // 겡치지 않게 줄(lane) 배정
    const lanes = [];
    for (const seg of segs) {
      let lane = lanes.findIndex((occ) => occ.slice(seg.s, seg.e + 1).every((x) => !x));
      if (lane < 0) { lane = lanes.length; lanes.push(Array(week.length).fill(false)); }
      for (let i = seg.s; i <= seg.e; i++) lanes[lane][i] = true;
      seg.lane = lane;
    }
    const shownLanes = Math.min(lanes.length, MAX_LANES);
    const hiddenPerDay = Array(week.length).fill(0);
    for (const seg of segs) {
      if (seg.lane < MAX_LANES) continue;
      for (let i = seg.s; i <= seg.e; i++) hiddenPerDay[i] += 1;
    }

    // 날짜 칸을 누르면 그 날짜만, 막대를 누르면 그 일정(연속된 휴가일 전체)까지 선택
    const select = (key, sp = null) => { state.selected = key; state.pick = sp && pickKey(sp); render(); };
    const picked = state.pick ? spans.find((sp) => pickKey(sp) === state.pick) : null;
    const inPick = (key) => !!picked && key >= picked.start && key <= picked.end;
    const children = [];

    week.forEach((d, i) => {
      const key = keys[i];
      const list = byDate.get(key) ?? [];
      const hol = holidays.get(key);
      const pick = inPick(key);
      const cls = ["day",
        d.getMonth() !== state.month && "outside",
        key === today && "today",
        key === state.selected && "selected",
        hol && "holiday",
        hol?.[0].company && "company",
        d.getDay() === 6 && "sat",
        d.getDay() === 0 && "sun",
        pick && "picked",
        pick && STATUS_LABEL[picked.status] && "pick-dashed", // 결재 진행 중이면 막대처럼 점선 테두리
        // 고른 날짜들을 한 덩어리로: 이웃 칸(좌·우, 위·아래 주의 같은 요일)이 같은 일정이 아닌 쪽에만 테두리
        pick && !(i > 0 && inPick(keys[i - 1])) && "pick-l",
        pick && !(i < keys.length - 1 && inPick(keys[i + 1])) && "pick-r",
        pick && !inPick(addDays(key, -7)) && "pick-t",
        pick && !inPick(addDays(key, 7)) && "pick-b",
      ].filter(Boolean).join(" ");
      // 고른 일정의 날짜는 그날 휴가 구분의 색으로 (사이에 낀 공휴일은 회색)
      const pickColor = pick ? (picked.runOf.has(key) ? typeColor(picked.runOf.get(key).type) : GAP_COLOR) : null;
      // 반차·반반차가 있는 날은 막대처럼 실제 쓴 시간대만 칠함 (종일 휴가를 먼저, 반차·반반차를 그 위에)
      const pickParts = (pick && picked.days.get(key)) || [];
      const split = pickParts.some((p) => p.f1 - p.f0 < 1);
      const line = i === 0 ? 0 : 1; // 칸 왼쪽 구분선 두께: 막대의 반차 경계와 같은 줄에 맞추려고 보정
      const at = (f) => `(${f} * (100% + ${line}px) - ${line}px)`;
      const overs = split ? [...pickParts].sort((x, y) => (y.f1 - y.f0) - (x.f1 - x.f0)).map((p) => h("span", {
        class: `${cls} pick-over`,
        style: { "--pick-color": typeColor(p.e.type), "clip-path": `inset(0 calc(100% - ${at(p.f1)}) 0 calc${at(p.f0)})` },
      })) : [];
      // 배경 칸 (클릭 영역)
      children.push(h("button", {
        type: "button", class: cls + (i === 0 ? " first" : "") + (split ? " split" : ""),
        style: { "grid-column": String(i + 1), "--pick-color": pickColor },
        "aria-label": `${d.getMonth() + 1}월 ${d.getDate()}일${hol ? " " + hol[0].name : ""}, 휴가 ${countPeople(list)}명`,
        onclick: () => select(key),
      }, overs));
      // 날짜 머리
      children.push(h("div", { class: `day-head${cls.replace("day", "")}`, style: { "grid-column": String(i + 1) } },
        h("span", { class: "day-top" },
          h("span", { class: "day-num" }, d.getDate()),
          list.length ? h("span", { class: "day-count" }, countPeople(list)) : null),
        hol ? h("span", { class: "holiday-name", title: hol.map((x) => x.name).join(", ") }, hol[0].name) : null,
      ));
      if (hiddenPerDay[i]) {
        children.push(h("button", {
          type: "button", class: "more",
          style: { "grid-column": String(i + 1), "grid-row": String(shownLanes + 2) },
          onclick: () => select(key),
        }, `${hiddenPerDay[i]}명 더`));
      }
    });

    // 한 일정에 속한 조각들은 함께 강조
    const hoverSpan = (id, on) => {
      for (const el of document.querySelectorAll(`.bar[data-span="${id}"]`)) el.classList.toggle("hover", on);
    };

    for (const seg of segs) {
      if (seg.lane >= MAX_LANES) continue;
      const sp = seg.sp;
      const range = sp.start === sp.end ? sp.start : `${sp.start} ~ ${sp.end}`;
      const detail = [...sp.days].map(([date, parts]) => `${date.slice(5)} ${parts.map((p) => entryLabel(p.e)).join(", ")}`);
      const statusLabel = STATUS_LABEL[sp.status] ?? null;
      const title = `${statusLabel ? `[${statusLabel}] ` : ""}${sp.name} (${sp.dept}) ${range}\n${detail.join("\n")}`;

      // 이번 주 구간을 run(같은 성격의 휴가)과 사이에 낀 공휴일 단위 조각으로 나눔
      const pieces = [];
      for (let i = seg.s; i <= seg.e; i++) {
        const run = sp.runOf.get(keys[i]) ?? null; // null: 사이에 낀 공휴일
        const last = pieces[pieces.length - 1];
        if (last && last.run === run) last.e = i;
        else pieces.push({ run, s: i, e: i });
      }
      // 종일 휴가의 구분 문구는 이번 주에서 그 run이 마지막으로 나오는 조각에 적음
      const lastPiece = new Map();
      for (const p of pieces) if (p.run) lastPiece.set(p.run, p);
      // 이름은 회색(공휴일) 조각을 건너뛰고 첫 휴가 조각에 적음
      const namePiece = pieces.find((p) => p.run) ?? pieces[0];

      pieces.forEach((p, k) => {
        const contL = k > 0 || seg.contL, contR = k < pieces.length - 1 || seg.contR;
        const gap = !p.run;
        const paint = gap ? null : paintBar(sp, p.run, keys.slice(p.s, p.e + 1), contL ? 0 : 6, contR ? 0 : 6, lastPiece.get(p.run) === p);
        children.push(h("button", {
          type: "button",
          class: ["bar", statusLabel && `st-${sp.status}`, gap && "gap", contL && "cont-left", contR && "cont-right", sp === picked && "hover"].filter(Boolean).join(" "),
          "data-span": sp.id,
          style: {
            "--type-color": gap ? GAP_COLOR : typeColor(p.run.type),
            "background-image": paint?.background,
            "grid-column": `${p.s + 1} / ${p.e + 2}`,
            "grid-row": String(seg.lane + 2),
          },
          title,
          onmouseenter: () => hoverSpan(sp.id, true),
          onmouseleave: () => { if (sp !== picked) hoverSpan(sp.id, false); },
          // 막대를 누르면 누른 위치의 날짜와 그 일정 전체를 선택
          onclick: (ev) => {
            const rect = ev.currentTarget.getBoundingClientRect();
            const cols = p.e - p.s + 1;
            const idx = Math.min(cols - 1, Math.max(0, Math.floor(((ev.clientX - rect.left) / rect.width) * cols)));
            select(keys[p.s + idx], sp);
          },
        },
          paint?.overs,
          paint ? h("span", { class: "chip-types" }, paint.labels) : null,
          p === namePiece ? h("span", { class: "chip-name", style: paint && { "--name-bg": paint.nameBg } }, sp.name) : null,
          p === namePiece && statusLabel ? h("span", { class: "chip-status" }, sp.status === "cancel" ? "취소중" : "결재중") : null,
        ));
      });
    }

    // days of the previous / next month: a veil above the bars washes the whole column out
    week.forEach((d, i) => {
      if (d.getMonth() !== state.month) children.push(h("div", { class: "outside-veil", style: { "grid-column": String(i + 1) } }));
    });

    return h("div", {
      class: "week",
      style: { "grid-template-rows": `auto repeat(${shownLanes}, 22px) auto 1fr` },
    }, children);
  }

  /* ---------- 렌더링 ---------- */

  const app = document.getElementById("app");

  // The top bar (with the search box) is built once and only updated in place.
  // Re-creating the search input on every keystroke breaks Korean IME composition
  // (characters end up split into jamo).
  const searchInput = h("input", {
    id: "search", type: "search", placeholder: "이름 또는 부서 검색",
    oninput: (ev) => { state.query = ev.target.value; render(); },
  });
  const titleEl = h("h1", { class: "month-title" });
  const metaEl = h("div", { class: "meta" }); // refresh · clear · theme
  // Built once and only updated in place: the refresh button is always the
  // same element, so its spin animation is never interrupted by a re-render.
  const refreshBtn = iconButton("refresh", "휴가 정보 갱신", { onclick: () => requestRefresh() });
  const failedEl = h("span", { class: "refresh-failed" },
    "자동으로 받지 못했어요. ",
    h("a", { href: POWERAPPS_URL, target: "_blank", rel: "noopener" }, "Power Apps"),
    "에 로그인되어 있는지 확인하고 직접 열어주세요.");
  const clearDataBtn = iconButton("trash", "수집 데이터 지우기", {
    class: "danger",
    onclick: async () => {
      if (!confirm("수집한 휴가 데이터를 모두 지울까요?")) return;
      // department selection belongs to the collected org chart, so reset it too
      state.depts.clear();
      saveDepts();
      // the `all` flag is a setting, not collected data: keep it
      const { all } = await chrome.storage.local.get("all");
      await chrome.storage.local.clear();
      if (all !== undefined) await chrome.storage.local.set({ all });
      refreshDownloads(); // 공휴일·최신 버전은 수집한 휴가 데이터가 아니므로 바로 다시 받음
    },
  });
  // Theme switch: collapsed it is one button showing the current theme; clicking it splits that
  // button into the three choices (system / light / dark) in place, and picking one merges them back.
  const themeEl = h("span", { class: "theme-switch", role: "group", "aria-label": "테마" });
  const themeOpts = THEMES.map((t) => iconButton(t, THEME_LABELS[t], {
    class: "theme-opt",
    onclick: (ev) => {
      ev.stopPropagation();
      if (!themeEl.classList.contains("open")) { setThemeOpen(true); return; }
      theme = t;
      try { localStorage.setItem("vb.theme", theme); } catch {}
      applyTheme(theme);
      setThemeOpen(false);
    },
  }));
  themeEl.append(...themeOpts);
  function setThemeOpen(open) {
    themeEl.classList.toggle("open", open);
    themeOpts.forEach((btn, i) => {
      const t = THEMES[i], current = t === theme;
      btn.classList.toggle("current", current);
      btn.setAttribute("aria-pressed", String(current));
      // collapsed: only the current one is visible / focusable
      btn.tabIndex = open || current ? 0 : -1;
      const tip = open ? THEME_LABELS[t] : `테마: ${THEME_LABELS[t]}`;
      btn.setAttribute("aria-label", tip);
      btn.dataset.tip = tip;
    });
    if (open) themeOpts[THEMES.indexOf(theme)].focus();
  }
  setThemeOpen(false);
  document.addEventListener("click", (ev) => {
    if (themeEl.classList.contains("open") && !themeEl.contains(ev.target)) setThemeOpen(false);
  });
  themeEl.addEventListener("keydown", (ev) => {
    if (ev.key === "Escape" && themeEl.classList.contains("open")) { ev.stopPropagation(); setThemeOpen(false); }
  });
  metaEl.append(refreshBtn, failedEl, clearDataBtn, themeEl);
  const balanceEl = h("div", { class: "balance", "aria-live": "polite" });
  // own remaining leave; clicking opens everyone's leave status (built once, updated in renderBalance)
  const balanceBtn = h("button", { type: "button", class: "balance-btn", onclick: () => openPopup() });
  balanceEl.append(balanceBtn);
  // month navigation, placed just above the calendar's top-right corner
  const legendSlot = h("span", { class: "legend-slot" });
  // show / hide the Saturday and Sunday columns (kept across visits)
  const weekendBtn = h("button", {
    type: "button", class: "legend-item weekend-toggle",
    title: "토·일요일 칸을 함께 표시",
    onclick: () => {
      state.showWeekend = !state.showWeekend;
      saveShowWeekend();
      // hiding the weekend while a Saturday/Sunday is selected: move the selection to the next Monday
      if (!state.showWeekend) state.selected = toWeekday(state.selected);
      render();
    },
  }, h("span", { class: "swatch" }), h("span", { class: "legend-label" }, "주말"));
  const navEl = h("div", { class: "nav-buttons" },
    legendSlot, // leave-type filter, left of the month navigation
    weekendBtn,
    iconButton("prev", "이전 달", { class: "nav-arrow", onclick: () => move(-1) }),
    h("button", {
      type: "button",
      onclick: () => {
        state.year = now.getFullYear(); state.month = now.getMonth(); state.selected = state.showWeekend ? today : toWeekday(today); state.pick = null;
        calAutoTop = calEl.scrollTop; // even within the same month, bring today's week back up
        render();
      },
    }, "오늘"),
    iconButton("next", "다음 달", { class: "nav-arrow", onclick: () => move(1) }),
  );
  // Row above the three panels:
  //   above the org chart  -> search
  //   above the calendar   -> month title + collection status (left), leave-type filter + month navigation (right)
  //   above the day detail -> own remaining leave
  const searchIcon = h("span", { class: "search-icon" });
  searchIcon.innerHTML = ICONS.search;
  const searchWrap = h("div", { class: "search-wrap" }, searchIcon, searchInput);
  const headEl = h("div", { class: "calendar-head" },
    h("div", { class: "calendar-head-left" }, titleEl, metaEl),
    navEl,
  );
  // the user's own remaining leave, shown small on the right above the day detail
  const legendWrap = h("div", { class: "legend-wrap" }, balanceEl);
  // The layout and the head row stay mounted; only the sidebar / calendar / detail panels are swapped
  // on each render, so the search input is never detached while typing.
  let sideEl = h("aside", { class: "org" });
  let calEl = h("section", { class: "calendar" });
  let detailEl = h("aside", { class: "detail" });
  const layoutEl = h("div", { class: "layout" }, searchWrap, headEl, legendWrap, sideEl, calEl, detailEl);

  /* ---------- site access check ----------
     If Chrome's "site access" for this extension is off (e.g. "on click"), the content scripts never
     run and nothing gets collected. Check it whenever the calendar opens and explain how to fix it. */
  const ACCESS_SITES = [
    { label: "Power Apps(휴가 정보)", origins: ["https://apps.powerapps.com/*", "https://runtime-app.powerplatform.com/*"] },
    { label: "Teams 조직도", origins: ["https://teams-orgchartweb-gqbcd2hpdgdxegar.koreacentral-01.azurewebsites.net/*"] },
  ];
  const accessEl = h("div", { class: "access-warning", role: "alert" });
  accessEl.hidden = true;

  async function checkAccess() {
    const missing = [];
    for (const site of ACCESS_SITES) {
      try {
        if (!(await chrome.permissions.contains({ origins: site.origins }))) missing.push(site);
      } catch { /* cannot tell: assume fine */ }
    }
    if (!missing.length) { accessEl.hidden = true; accessEl.replaceChildren(); return; }
    accessEl.hidden = false;
    accessEl.replaceChildren(
      h("strong", {}, "사이트 액세스가 꺼져 있어요: "),
      missing.map((m) => m.label).join(", "),
      h("span", { class: "access-help" },
        " — 수집이 되지 않습니다. 오른쪽 버튼으로 허용하거나, chrome://extensions → 휴가 캘린더 → 세부정보 → 사이트 액세스를 \"특정 사이트에서\"로 바꿔주세요. 바꾼 뒤에는 Power Apps / Teams 탭을 새로고침하세요."),
      h("button", {
        type: "button", class: "access-grant",
        onclick: async () => {
          try {
            await chrome.permissions.request({ origins: missing.flatMap((m) => m.origins) });
          } catch { /* not allowed from here: the text above explains the manual way */ }
          checkAccess();
        },
      }, "권한 허용"),
    );
  }
  chrome.permissions?.onAdded?.addListener(checkAccess);
  chrome.permissions?.onRemoved?.addListener(checkAccess);

  // 설치된 버전보다 새 버전이 있으면 안내 (압축해제 확장이라 자동으로 설치되지는 않음)
  const updateEl = h("div", { class: "update-notice", role: "status" });
  updateEl.hidden = true;
  function showUpdate(latest) {
    const current = chrome.runtime.getManifest().version;
    updateEl.hidden = !latest || !isNewer(latest, current);
    updateEl.replaceChildren(...(updateEl.hidden ? [] : [
      h("strong", {}, `새 버전 ${latest}이 있어요`),
      h("span", {}, `현재 ${current}`),
      h("a", { href: `${REPO_URL}#업데이트`, target: "_blank", rel: "noopener" }, "업데이트 방법 보기"),
    ]));
  }

  // Panels are rebuilt on every render; carry their scroll position over so clicking inside a
  // scrolled panel does not jump back to the top.
  let lastMonthKey = null;
  let lastSelected = null;
  function swapKeepingScroll(oldEl, newEl, keep) {
    const top = oldEl.scrollTop;
    oldEl.replaceWith(newEl);
    if (keep && top) newEl.scrollTop = top;
  }

  // A busy month makes the calendar scroll; put today's week right under the pinned weekday
  // header so it is not hidden below the fold. Returns the resulting scrollTop.
  let calAutoTop = null; // scrollTop set by alignToday; differs once the user scrolls the calendar
  function alignToday(cal) {
    const week = cal.querySelector(".day-head.today:not(.outside)")?.closest(".week");
    if (!week) return cal.scrollTop;
    const header = cal.querySelector(".weekday-row")?.offsetHeight ?? 0;
    const top = week.getBoundingClientRect().top - cal.getBoundingClientRect().top + cal.scrollTop - header;
    cal.scrollTop = Math.max(0, top);
    return cal.scrollTop;
  }
  app.replaceChildren(accessEl, updateEl, layoutEl);

  function render() {
    const { holidays, updatedAt } = state.data;
    const hasPending = state.data.entries.some((e) => e.status !== "approved");
    // 결재중 숨김: 신청 결재중은 빼고, 취소 결재중은 원래(승인) 휴가로 표시
    const entries = state.showPending ? state.data.entries
      : state.data.entries.filter((e) => e.status !== "pending" && !e.id.startsWith("cancel:"))
          .map((e) => (e.status === "cancel" ? { ...e, status: "approved" } : e));
    const weeks = monthGrid(state.year, state.month, state.showWeekend);
    const from = ymd(weeks[0][0]);
    const to = ymd(weeks[weeks.length - 1].at(-1));

    const depts = [...new Set(entries.map((e) => e.dept).filter(Boolean))].sort((a, b) => a.localeCompare(b, "ko"));
    const types = [...new Set(entries.map((e) => e.type))].sort((a, b) => a.localeCompare(b, "ko"));

    const q = state.query.trim();
    // 검색/필터는 전체 기간에 적용 (달을 넘나드는 일정도 일수가 정확하도록)
    const base = entries.filter((e) =>
      matchesQuery(q, e.name, e.dept) &&
      !state.hiddenTypes.has(e.type)
    );
    const deptSet = effectiveDepts(state.org, state.depts);
    const matched = state.depts.size === 0 ? base : base.filter((e) => deptSet.has(e.dept));
    const filtered = matched.filter((e) => e.date >= from && e.date <= to);
    const byDate = new Map();
    for (const e of filtered) {
      const list = byDate.get(e.date) ?? [];
      list.push(e);
      byDate.set(e.date, list);
    }
    const monthPrefix = `${state.year}-${String(state.month + 1).padStart(2, "0")}`;


    // update the persistent top bar in place (the search input itself is never replaced)
    weekendBtn.setAttribute("aria-pressed", String(state.showWeekend));
    titleEl.replaceChildren(`${state.year}년 `, h("strong", {}, `${state.month + 1}월`));
    if (searchInput.value !== state.query) searchInput.value = state.query;
    renderBalance();

    const rf = state.refresh;
    const running = rf?.status === "running" && Date.now() - rf.at < 3 * 60_000;
    // update the status line in place (see refreshBtn above)
    const collected = updatedAt
      ? `\n마지막 수집 ${new Date(updatedAt).toLocaleString("ko-KR", {
          month: "long", day: "numeric", hour: "2-digit", minute: "2-digit",
        })}`
      : "";
    const refreshTip = (running ? "갱신 중…" : "휴가 정보 갱신") + collected;
    refreshBtn.disabled = running;
    refreshBtn.classList.toggle("spinning", running);
    refreshBtn.dataset.tip = refreshTip;
    refreshBtn.setAttribute("aria-label", refreshTip);
    failedEl.hidden = !(rf?.status === "failed" && !running);
    clearDataBtn.hidden = !updatedAt;

    const legend = types.length
      ? h("div", { class: "legend", role: "group", "aria-label": "휴가 구분 필터" },
          types.map((t) => h("button", {
            type: "button", class: "legend-item",
            "aria-pressed": String(!state.hiddenTypes.has(t)),
            style: { "--type-color": typeColor(t) },
            onclick: () => {
              if (state.hiddenTypes.has(t)) state.hiddenTypes.delete(t); else state.hiddenTypes.add(t);
              render();
            },
          }, h("span", { class: "swatch" }), h("span", { class: "legend-label" }, t))),
          hasPending
            ? h("button", {
                type: "button", class: "legend-item legend-pending",
                "aria-pressed": String(state.showPending),
                title: "결재가 진행 중인 휴가 신청·취소를 함께 표시",
                onclick: () => { state.showPending = !state.showPending; saveShowPending(); render(); },
              }, h("span", { class: "swatch" }), h("span", { class: "legend-label" }, "결재중"))
            : null)
      : null;

    const spans = buildSpans(matched, holidays);
    const days = state.showWeekend ? DAY_NAMES : WEEKDAYS; // 주말을 보이면 일~토
    const calendar = h("section", { class: "calendar", "aria-label": "월간 휴가 캘린더", style: { "--cols": String(days.length) } },
      h("div", { class: "weekday-row" },
        days.map((w, i) => h("div", { class: ["weekday", state.showWeekend && i === 0 && "sun", state.showWeekend && i === 6 && "sat"].filter(Boolean).join(" ") }, w))),
      weeks.map((week) => renderWeek(week, spans, byDate, holidays)),
    );

    const sel = state.selected;
    // 다른 달로 넘겨도 선택한 날짜의 목록은 그대로 보이도록, 화면에 보이는 기간이 아니라 전체에서 찾음
    const selEntries = matched.filter((e) => e.date === sel);
    const selDow = new Date(sel + "T00:00:00").getDay();
    // 쉬는 날이면 무슨 날인지 목록 맨 위에 (공휴일·회사 휴일이 주말과 겹치면 휴일 이름만)
    const dayOff = (cls, name, type) => h("li", { class: `day-off ${cls}` },
      h("div", { class: "detail-main" },
        h("span", { class: "detail-name" }, name),
        type ? h("span", { class: "detail-type" }, type) : null));
    const selDaysOff = holidays.has(sel)
      ? holidays.get(sel).map((x) => (x.company ? dayOff("company", x.name, "회사 휴일") : dayOff("holiday", x.name, "공휴일")))
      : selDow === 0 || selDow === 6 ? [dayOff("weekend", "주말")] : [];
    const detail = h("aside", { class: "detail", "aria-live": "polite" },
      h("h2", {}, `${Number(sel.slice(5, 7))}월 ${Number(sel.slice(8, 10))}일`,
        h("span", { class: "detail-weekday" }, `${DAY_NAMES[selDow]}요일`),
        selEntries.length ? h("span", { class: "detail-count" }, `휴가 ${countPeople(selEntries)}명`) : null),
      selEntries.length === 0 && selDaysOff.length === 0
        ? h("p", { class: "empty" }, "이 날은 휴가자가 없습니다.")
        : h("ul", { class: "detail-list" },
            selDaysOff,
            selEntries.map((e) => h("li", { class: e.status !== "approved" ? `st-${e.status}` : null, style: { "--type-color": typeColor(e.type) } },
              h("div", { class: "detail-main" },
                h("span", { class: "detail-name" }, e.name,
                  STATUS_LABEL[e.status] ? h("span", { class: "detail-status" }, STATUS_LABEL[e.status]) : null),
                h("span", { class: "detail-type" }, entryLabel(e))),
              h("div", { class: "detail-sub" },
                h("span", {}, e.dept),
                e.period ? h("span", { class: "detail-period" }, e.period) : null)))),
    );

    // org-chart sidebar: people on leave this month per department
    const peopleByDept = new Map();
    for (const e of base) {
      if (!e.date.startsWith(monthPrefix)) continue;
      const set = peopleByDept.get(e.dept) ?? new Set();
      set.add(e.name);
      peopleByDept.set(e.dept, set);
    }
    // flat checkbox row (departments without an org-tree node, or every department before the tree is loaded)
    const deptRow = (d) => h("li", { class: "org-node" },
      h("div", { class: ["org-row", state.depts.has(d) && "selected"].filter(Boolean).join(" ") },
        h("span", { class: "org-caret-space" }),
        h("button", {
          type: "button", class: "org-name", "aria-pressed": String(state.depts.has(d)),
          onclick: () => toggleDept(d),
        },
          h("span", { class: "org-check" }),
          h("span", { class: "org-label" }, d),
          peopleByDept.get(d)?.size ? h("span", { class: "org-count" }, peopleByDept.get(d).size) : null)));
    const clearBtn = state.depts.size
      ? h("button", {
          type: "button", class: "tag-clear",
          onclick: () => { state.depts.clear(); saveDepts(); render(); },
        }, "선택 해제")
      : null;

    let sidebar;
    if (state.org) {
      const known = new Set(state.org.nodes.map((n) => n.name));
      const others = depts.filter((d) => !known.has(d));
      sidebar = h("aside", { class: "org" },
        h("div", { class: "org-head" }, h("h2", {}, state.org.company || "조직도"),
          h("div", { class: "org-head-actions" }, clearBtn, orgRefreshControl())),
        renderOrgTree(state.org, peopleByDept),
        // structure could not be read as a hierarchy -> show what the page looked like (no names)
        state.org.nodes.length > 3 && state.org.nodes.every((n) => !n.parent)
          ? h("details", { class: "diag org-diag" },
              h("summary", {}, "조직도 구조를 읽지 못했어요 (진단 정보)"),
              h("pre", {}, JSON.stringify(state.org.diag ?? {}, null, 2)))
          : null,
        others.length
          ? h("div", { class: "org-others" },
              h("p", { class: "org-others-title" }, "조직도에 없는 부서"),
              h("ul", { class: "org-tree" }, others.map(deptRow)))
          : null,
      );
    } else {
      // no org chart yet: same checkbox UI, as a flat list of departments found in the leave data
      const list = [...new Set([...depts, ...state.depts])].sort((a, b) => a.localeCompare(b, "ko"));
      sidebar = h("aside", { class: "org" },
        h("div", { class: "org-head" }, h("h2", {}, "부서"),
          h("div", { class: "org-head-actions" }, clearBtn, orgRefreshControl())),
        list.length
          ? h("ul", { class: "org-tree" }, list.map(deptRow))
          : h("p", { class: "org-hint-empty" }, "휴가 데이터가 들어오면 부서 목록이 표시됩니다."),
        orgHint(),
      );
    }

    legendSlot.replaceChildren(...(legend ? [legend] : []));
    // keep scroll positions; the calendar jumps to today's week when the month changes (and keeps
    // following it, e.g. as data arrives, until the user scrolls), the day detail resets only when
    // another day is selected
    const monthKey = `${state.year}-${state.month}`;
    swapKeepingScroll(sideEl, sidebar, true); sideEl = sidebar;
    const followToday = monthKey !== lastMonthKey || calEl.scrollTop === calAutoTop;
    swapKeepingScroll(calEl, calendar, !followToday); calEl = calendar;
    calAutoTop = followToday ? alignToday(calendar) : null;
    swapKeepingScroll(detailEl, detail, state.selected === lastSelected); detailEl = detail;
    lastMonthKey = monthKey;
    lastSelected = state.selected;
  }

  /* ---------- 시작 ---------- */

  /* ---------- own leave balance ---------- */

  // 0.5 -> "0.5", 6 -> "6"
  const fmtDays = (n) => (n == null ? "-" : String(Math.round(n * 100) / 100));

  // own remaining leave as a small button; it opens the leave status popup (everyone's balance)
  function renderBalance() {
    const b = state.balance ?? {};
    // show nothing at all (no button, no popup) until the user's own balance has been loaded
    if (!b.annual) { balanceBtn.replaceChildren(); balanceEl.hidden = true; return; }
    const parts = [];
    const item = (v, cls, prefix) => h("span", { class: `balance-item ${cls}` },
      prefix ? h("span", { class: "balance-label" }, prefix) : null,
      h("strong", {}, fmtDays(v.remain)),
      h("span", { class: "balance-total" }, `/ ${fmtDays(v.total)}일`));
    if (b.annual) parts.push(item(b.annual, "annual"));
    // long-service leave only when the user actually has some
    if (b.longService && (b.longService.total ?? 0) > 0) parts.push(item(b.longService, "long", "근속"));
    // everyone's balance only with the `all` flag on (chrome.storage.local.set({ all: true }))
    const hasEveryone = state.all && (state.balances?.annual?.rows?.length ?? 0) > 0;
    balanceBtn.replaceChildren(...parts);
    balanceBtn.disabled = !hasEveryone;
    balanceBtn.dataset.tip = hasEveryone ? "전체 연차 현황 보기" : "내 잔여 연차";
    balanceEl.hidden = false;
  }

  /* ---------- leave status popup (everyone's remaining leave) ---------- */

  const popup = { open: false, depts: new Set(), query: "", sort: { key: "dept", dir: 1 } };
  const NO_DEPT = "부서 정보 없음";

  const popupSearch = h("input", {
    type: "search", class: "popup-search", placeholder: "이름 검색",
    oninput: (ev) => { popup.query = ev.target.value; renderPopup(); },
  });
  const popupSub = h("span", { class: "popup-sub" });
  let popupSide = h("div", { class: "popup-side" });
  let popupBody = h("div", { class: "popup-body" });
  const popupBox = h("div", { class: "popup", role: "dialog", "aria-modal": "true", "aria-label": "연차 현황" },
    h("div", { class: "popup-head" },
      h("div", { class: "popup-title" }, h("h2", {}, "연차 현황"), popupSub),
      popupSearch,
      iconButton("close", "닫기", { class: "popup-close", onclick: () => closePopup() })),
    popupSide,
    popupBody);
  const popupEl = h("div", { class: "popup-backdrop", onclick: (ev) => { if (ev.target === popupEl) closePopup(); } }, popupBox);
  popupEl.hidden = true;
  document.body.append(popupEl);

  function openPopup() {
    popup.open = true;
    popup.depts = new Set(state.depts); // start from the calendar's department selection
    renderPopup();
    popupEl.hidden = false;
    popupSearch.focus();
  }
  function closePopup() {
    popup.open = false;
    popupEl.hidden = true;
    balanceBtn.focus();
  }

  // one row per person: current year's annual balance + long-service balance, department via email
  function buildPeople() {
    const year = String(new Date(Date.now() + 9 * 3600e3).getUTCFullYear());
    const deptByEmail = new Map();
    const deptByName = new Map();
    for (const e of state.data.entries) { // entries are sorted by date: later ones win
      if (e.email && e.dept) deptByEmail.set(e.email, e.dept);
      if (e.dept) deptByName.set(e.name, e.dept);
    }
    const byEmail = new Map();
    for (const r of state.balances?.annual?.rows ?? []) {
      const key = r.email || r.name;
      const prev = byEmail.get(key);
      // prefer this year's row, otherwise the latest year
      if (!prev || r.year === year || (prev.year !== year && String(r.year ?? "") > String(prev.year ?? ""))) byEmail.set(key, r);
    }
    const longByEmail = new Map((state.balances?.longService?.rows ?? []).map((r) => [r.email || r.name, r]));
    return [...byEmail.entries()].map(([key, r]) => ({
      name: r.name || key,
      email: r.email,
      dept: deptByEmail.get(r.email) || deptByName.get(r.name) || NO_DEPT,
      year: r.year,
      total: r.total, used: r.used ?? (r.total != null && r.remain != null ? r.total - r.remain : null), remain: r.remain,
      long: longByEmail.get(key) ?? null,
    }));
  }

  function renderPopup() {
    if (!popup.open) return;
    const people = buildPeople();
    const me = state.me?.email ?? null;
    const year = people.find((p) => p.year)?.year;
    popupSub.textContent = `${year ? year + "년 · " : ""}${people.length}명`;

    // sidebar: same department tree / list as the calendar, counting people per department
    const peopleByDept = new Map();
    for (const p of people) {
      const set = peopleByDept.get(p.dept) ?? new Set();
      set.add(p.email || p.name);
      peopleByDept.set(p.dept, set);
    }
    const onToggle = (name) => { toggleIn(popup.depts, name); renderPopup(); };
    const flatRow = (d) => h("li", { class: "org-node" },
      h("div", { class: ["org-row", popup.depts.has(d) && "selected"].filter(Boolean).join(" ") },
        h("span", { class: "org-caret-space" }),
        h("button", { type: "button", class: "org-name", "aria-pressed": String(popup.depts.has(d)), onclick: () => onToggle(d) },
          h("span", { class: "org-check" }),
          h("span", { class: "org-label" }, d),
          peopleByDept.get(d)?.size ? h("span", { class: "org-count" }, peopleByDept.get(d).size) : null)));
    const known = new Set(state.org ? state.org.nodes.map((n) => n.name) : []);
    const others = [...peopleByDept.keys()].filter((d) => !known.has(d)).sort((a, b) =>
      (a === NO_DEPT) - (b === NO_DEPT) || a.localeCompare(b, "ko"));
    const side = h("div", { class: "popup-side" },
      h("div", { class: "org-head" },
        h("h3", {}, state.org?.company || "부서"),
        popup.depts.size ? h("button", { type: "button", class: "tag-clear", onclick: () => { popup.depts.clear(); renderPopup(); } }, "선택 해제") : null),
      state.org ? renderOrgTree(state.org, peopleByDept, { sel: popup.depts, onToggle, rerender: renderPopup }) : null,
      others.length
        ? h("div", { class: state.org ? "org-others" : "" },
            state.org ? h("p", { class: "org-others-title" }, "조직도에 없는 부서") : null,
            h("ul", { class: "org-tree" }, others.map(flatRow)))
        : null);

    // table
    const deptSet = effectiveDepts(state.org, popup.depts);
    const q = popup.query.trim();
    const rows = people.filter((p) =>
      (popup.depts.size === 0 || deptSet.has(p.dept)) &&
      matchesQuery(q, p.name, p.dept));
    const { key, dir } = popup.sort;
    // departments follow the org chart order; "no department" always last
    const deptOrder = new Map((state.org?.nodes ?? []).map((n, i) => [n.name, i]));
    const deptCmp = (a, b) => (a === NO_DEPT) - (b === NO_DEPT)
      || (deptOrder.get(a) ?? 1e9) - (deptOrder.get(b) ?? 1e9)
      || a.localeCompare(b, "ko");
    const value = (p) => (key === "long" ? p.long?.remain ?? null : p[key]);
    // long-service column: people who never had any go last in both directions, so someone who
    // used it all up (0 left) still ranks above someone who never had it
    const hasLong = (p) => (p.long?.total ?? 0) > 0;
    rows.sort((a, b) => {
      let c;
      if (key === "long" && hasLong(a) !== hasLong(b)) return hasLong(a) ? -1 : 1;
      if (key === "dept") c = deptCmp(a.dept, b.dept);
      else {
        const va = value(a), vb = value(b);
        c = typeof va === "number" || typeof vb === "number"
          ? (va ?? -Infinity) - (vb ?? -Infinity)
          : String(va ?? "").localeCompare(String(vb ?? ""), "ko");
      }
      return c * dir || deptCmp(a.dept, b.dept) || a.name.localeCompare(b.name, "ko");
    });
    const showLong = people.some((p) => (p.long?.total ?? 0) > 0);
    const cols = [["name", "이름"], ["dept", "부서"], ["total", "부여"], ["used", "사용"], ["remain", "잔여"]];
    if (showLong) cols.push(["long", "근속 잔여"]);
    const head = h("tr", {}, cols.map(([k, label]) => h("th", { class: ["total", "used", "remain", "long"].includes(k) ? "num" : "" },
      h("button", {
        type: "button", class: "sort-btn", "aria-sort": key === k ? (dir > 0 ? "ascending" : "descending") : "none",
        onclick: () => { popup.sort = { key: k, dir: key === k ? -dir : 1 }; renderPopup(); },
      }, label, key === k ? h("span", { class: "sort-mark" }, dir > 0 ? "▲" : "▼") : null))));
    const body = rows.map((p) => h("tr", { class: p.email && p.email === me ? "me" : "" },
      h("td", {}, p.name, p.email && p.email === me ? h("span", { class: "me-tag" }, "나") : null),
      h("td", { class: p.dept === NO_DEPT ? "muted" : "" }, p.dept),
      h("td", { class: "num" }, fmtDays(p.total)),
      h("td", { class: "num" }, fmtDays(p.used)),
      h("td", { class: "num remain" }, fmtDays(p.remain)),
      showLong ? h("td", { class: "num" }, p.long && (p.long.total ?? 0) > 0 ? `${fmtDays(p.long.remain)} / ${fmtDays(p.long.total)}` : "-") : null));
    const table = h("div", { class: "popup-body" },
      rows.length
        ? h("table", { class: "balance-table" }, h("thead", {}, head), h("tbody", {}, body))
        : h("p", { class: "empty" }, people.length ? "조건에 맞는 사람이 없습니다." : "아직 수집된 연차 정보가 없습니다. 휴가 정보를 갱신해 주세요."));

    swapKeepingScroll(popupSide, side, true); popupSide = side;
    swapKeepingScroll(popupBody, table, true); popupBody = table;
  }

  /* ---------- auto refresh ---------- */

  const STALE_MS = 60 * 60_000; // refresh automatically when data is older than 1 hour

  function requestRefresh() {
    state.refresh = { status: "running", at: Date.now() };
    render();
    chrome.runtime.sendMessage({ type: "refresh" });
  }

  let autoChecked = false;
  /* ---------- org chart refresh (Teams org chart opened in a background tab) ---------- */

  const ORG_STALE_MS = 7 * 24 * 3600e3; // refresh the department tree weekly
  const orgRunning = () => state.orgRefresh?.status === "running" && Date.now() - state.orgRefresh.at < 2 * 60_000;

  function requestOrgRefresh() {
    state.orgRefresh = { status: "running", at: Date.now() };
    render();
    chrome.runtime.sendMessage({ type: "refresh-org" });
  }

  // small control in the sidebar header: refresh button, or a quiet "loading" label
  function orgRefreshControl() {
    if (orgRunning()) return h("span", { class: "org-loading" }, "조직도 불러오는 중…");
    return iconButton("refresh", "조직도 갱신", { class: "org-refresh", onclick: () => requestOrgRefresh() });
  }

  // hint under the flat department list while there is no org chart yet
  function orgHint() {
    const teamsLink = h("a", { href: "https://teams.cloud.microsoft/", target: "_blank", rel: "noopener" }, "Teams 웹");
    if (orgRunning()) return h("p", { class: "org-hint" }, "Teams에서 조직도를 불러오는 중이에요…");
    if (state.orgRefresh?.status === "failed") {
      return h("p", { class: "org-hint" }, "조직도를 자동으로 불러오지 못했어요. 크롬에서 ", teamsLink,
        "에 로그인되어 있는지 확인한 뒤 ↻ 버튼을 눌러주세요.");
    }
    return h("p", { class: "org-hint" }, "↻ 버튼을 누르면 ", teamsLink, "에서 조직도를 불러와 상위 부서까지 트리로 보여줘요.");
  }

  let orgAutoChecked = false;
  function maybeAutoRefreshOrg() {
    if (orgAutoChecked) return;
    orgAutoChecked = true;
    const recentlyFailed = state.orgRefresh?.status === "failed" && Date.now() - state.orgRefresh.at < 60 * 60_000;
    const stale = !state.org?.updatedAt || Date.now() - state.org.updatedAt > ORG_STALE_MS;
    if (stale && !orgRunning() && !recentlyFailed) requestOrgRefresh();
  }

  function maybeAutoRefresh() {
    if (autoChecked) return;
    autoChecked = true;
    const rf = state.refresh;
    const running = rf?.status === "running" && Date.now() - rf.at < 3 * 60_000;
    const recentlyFailed = rf?.status === "failed" && Date.now() - rf.at < 10 * 60_000;
    const empty = state.data.entries.length === 0;
    const stale = !state.data.updatedAt || Date.now() - state.data.updatedAt > STALE_MS;
    if (running) return;
    // no leave data yet -> always fetch; old data -> fetch unless it just failed
    if (empty || (stale && !recentlyFailed)) requestRefresh();
  }

  async function load() {
    const store = await chrome.storage.local.get(["vacations", "holidays", "updatedAt", "diag", "orgTree", "refresh", "balance", "balances", "me", "orgRefresh", "pending", "all", "publicHolidays", "latestManifest"]);
    showUpdate(store.latestManifest?.data.version);
    state.orgRefresh = store.orgRefresh ?? null;
    state.refresh = store.refresh ?? null;
    state.balance = store.balance ?? null;
    state.all = store.all === true;
    state.balances = state.all ? store.balances ?? null : null;
    if (!state.all && popup.open) closePopup();
    state.me = store.me ?? null;
    state.org = buildOrg(store.orgTree);
    state.data = normalize(store, store.publicHolidays?.data ?? {});
    state.diag = store.diag ?? null;
    render();
    renderPopup();
  }

  window.addEventListener("keydown", (e) => {
    if (popup.open) { if (e.key === "Escape") closePopup(); return; }
    if (e.target instanceof HTMLInputElement || e.target instanceof HTMLSelectElement) return;
    if (e.key === "ArrowLeft") move(-1);
    if (e.key === "ArrowRight") move(1);
  });

  // Power Apps에서 새 데이터가 들어오면 자동으로 다시 그립니다.
  chrome.storage.onChanged.addListener((_changes, area) => { if (area === "local") load(); });

  checkAccess();
  load().then(() => { maybeAutoRefresh(); maybeAutoRefreshOrg(); refreshDownloads(); });
})();
