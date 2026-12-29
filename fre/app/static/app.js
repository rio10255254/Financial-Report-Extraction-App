"use strict";
{
const $ = (id) => document.getElementById(id);
const token = location.hash.slice(1);
const SLOTS = ["Q1", "Q2", "Q3", "全年"];
const REGIONS = ["自訂", "台灣", "美股", "其他地區"];
const SOURCES = { twse: "證交所", q4: "投資人關係平台", edgar: "美國 SEC", web: "公司官網" };
const FILTERS = [["all", "全部"], ["fav", "常用"], ["gap", "有缺漏"], ["done", "齊全"], ["new", "未下載"]];

const state = { rows: new Map(), run: null, settings: {}, prefs: null, report: null, year: 0, filter: "all", query: "", picked: new Set(), open: null, log: [] };

/** 建立元素；文字一律走 textContent，外部來的標題與檔名不會被當成 HTML。 */
function h(tag, props = {}, ...children) {
  const node = document.createElement(tag);
  for (const [key, value] of Object.entries(props)) {
    if (value === undefined || value === false) continue;
    if (key.startsWith("on")) node.addEventListener(key.slice(2), value);
    else if (key in node && key !== "colSpan") node[key] = value;
    else node.setAttribute(key, value === true ? "" : value);
  }
  node.append(...children.filter((c) => c !== null && c !== undefined && c !== false && c !== ""));
  return node;
}

function icon(name) {
  const NS = "http://www.w3.org/2000/svg";
  const svg = document.createElementNS(NS, "svg");
  svg.setAttribute("class", "i");
  svg.setAttribute("aria-hidden", "true");
  svg.append(document.createElementNS(NS, "use"));
  svg.firstChild.setAttribute("href", `#i-${name}`);
  return svg;
}

// ── 通訊 ──

async function api(path, body) {
  let response;
  try {
    response = await fetch(`/api/${path}`, {
      method: body ? "POST" : "GET",
      headers: { "X-Token": token },
      body: body && JSON.stringify(body),
    });
  } catch {
    $("offline").hidden = false;
    throw new Error("程式沒有回應，請重新開啟");
  }
  const data = await response.json();
  if (!response.ok) throw new Error(data.error || "發生錯誤");
  return data;
}

const guard = (action) => async (...args) => {
  try { await action(...args); } catch (error) { toast(error.message); }
};

let toastTimer;
function toast(text, undo) {
  $("toast").replaceChildren(text, ...(undo ? [h("button", { onclick: () => { $("toast").hidePopover(); guard(undo)(); } }, "復原")] : []));
  if ($("toast").matches(":popover-open")) $("toast").hidePopover();
  $("toast").showPopover(); // 重新顯示才會疊在對話框之上
  clearTimeout(toastTimer);
  toastTimer = setTimeout(() => $("toast").hidePopover(), undo ? 8000 : 4500);
}

let loading = 0;
async function load(year = state.year) {
  const ticket = ++loading;
  const data = await api(`state?year=${year}`);
  if (ticket !== loading) return; // 快速切換年份時，只採用最後一次
  if (!state.prefs && data.prefs.filter === "fav" && data.rows.some((r) => r.favorite)) state.filter = "fav";
  Object.assign(state, { year: data.year, settings: data.settings, prefs: data.prefs, run: data.run });
  state.rows = new Map(data.rows.map((r) => [r.name, r]));
  for (const name of state.picked) if (!state.rows.has(name)) state.picked.delete(name);
  if (state.open && !state.rows.has(state.open)) state.open = null;
  $("version").textContent = `版本 ${data.version}`;
  showRelease(data.release);
  const subject = encodeURIComponent(`財報擷取系統 ${data.version} 意見反映`);
  $("feedback").href = `https://mail.google.com/mail/?view=cm&fs=1&to=rio91527@gmail.com&su=${subject}`;
  if (data.settings.theme === "auto") delete document.documentElement.dataset.theme;
  else document.documentElement.dataset.theme = data.settings.theme;
  render();
}

function listen() {
  const events = new EventSource(`/api/events?token=${encodeURIComponent(token)}`);
  let dropped = false;
  events.onopen = () => {
    $("offline").hidden = true;
    if (dropped) guard(() => load())(); // 斷線期間可能漏掉更新
    dropped = false;
  };
  events.onerror = () => { dropped = true; $("offline").hidden = false; };
  events.onmessage = ({ data }) => {
    const event = JSON.parse(data);
    if (event.kind === "rows" && event.year === state.year) {
      for (const row of event.rows) state.rows.set(row.name, row);
      schedule();
    } else if (event.kind === "run") {
      state.run = event.run;
      schedule();
    } else if (event.kind === "log" && event.name === state.open) {
      state.log.push(event.line);
      showLog();
    } else if (event.kind === "done") {
      guard(async () => {
        await load(); // 停止時尚在排隊的公司需要還原狀態
        if (document.hidden) document.title = "下載完成｜財報擷取系統"; // 回到視窗後的下一次重畫會還原
        if (event.names.length > 1 && !event.stopped) { state.report = event; render(); }
        else toast((event.stopped ? "已停止" : "下載完成") + (event.files ? `，新增 ${event.files} 個檔案` : "，沒有新檔案"));
      })();
    } else if (event.kind === "reload") {
      guard(async () => { await load(); if (event.focus) openDetail(event.focus); })();
    } else if (event.kind === "release") showRelease(event.release);
  };
}

/** 合併密集的更新；按住滑鼠時先不重畫，否則按到一半的按鈕會被換掉而失去點擊。 */
let scheduled = false;
let pressing = false;
function schedule() {
  if (scheduled) return;
  scheduled = true;
  setTimeout(() => { scheduled = false; if (pressing) schedule(); else render(); }, 60);
}
addEventListener("pointerdown", () => { pressing = true; }, true);
for (const type of ["pointerup", "pointercancel", "blur"])
  addEventListener(type, () => setTimeout(() => { pressing = false; }), true);

// ── 判讀 ──

const missing = (row) => SLOTS.filter((_, i) => row.coverage[i] === "missing");
// 狀態為 OK 代表已有來源完整下載，其他來源的失敗不影響結果
const incomplete = (row) => row.last?.failed.length > 0 && row.last.status !== "OK";
function kind(row) {
  if (!row.files.length && !row.last) return "new";
  return missing(row).length || !row.files.length || incomplete(row) ? "gap" : "done";
}

function status(row) {
  if (row.live === "working") return ["下載中…", "busy"];
  if (row.live === "waiting") return ["排隊中", ""];
  if (kind(row) === "new") return ["", ""];
  if (kind(row) === "done") return ["齊全", ""];
  if (!row.files.length || !missing(row).length) return [explain(row).short, "bad"];
  return [explain(row).short, "bad"];
}

function explain(row) {
  const reasons = new Set(row.last?.reasons || []);
  if (reasons.has("contact") && !state.settings.sec_contact)
    return { short: "需要 SEC 信箱", text: "這家公司主要靠美國 SEC 下載，填寫聯絡信箱後再試一次。", contact: true, code: "contact" };
  if (reasons.has("contact"))
    return { code: "retry", short: "可以重試了", text: "SEC 信箱已經填好，再試一次就能下載。" };
  if (reasons.has("busy"))
    return { code: "busy", short: "證交所忙線", text: "證交所暫時限制查詢，通常過幾分鐘就會恢復。請晚點再試一次。" };
  if (incomplete(row))
    return { code: "failed", short: "部分下載失敗", text: `有 ${row.last.failed.length} 個檔案沒有下載成功，通常再試一次就可以。` };
  if (reasons.has("blocked"))
    return { code: "blocked", short: "網站拒絕存取", text: "網站擋下了自動下載。可以晚點再試，或到官網下載後，把 PDF 拖進這裡。" };
  if (reasons.has("network"))
    return { code: "network", short: "連不上網站", text: "請確認網路連線，再試一次。" };
  if (!row.last)
    return { short: "有缺漏", text: "資料夾裡沒有這些季別的檔案，可以重新下載看看。" };
  if (row.files.length)
    return { short: "來源沒有提供", text: "來源沒有提供這些季別，可能尚未公布。如果這家公司本來就不發布，可以標為不適用。" };
  return { short: "找不到財報", text: `來源沒有 ${state.year} 年的財報，可能尚未公布，或官網改版了。` };
}

function visible() {
  const query = state.query.trim().toLowerCase();
  return [...state.rows.values()].filter((row) =>
    (state.filter === "all" || (state.filter === "fav" ? row.favorite : kind(row) === state.filter)) &&
    (!query || `${row.name} ${row.label}`.toLowerCase().includes(query)));
}

/** 有勾選就下載勾選的，否則下載目前畫面上顯示的。 */
function targets() {
  return state.picked.size ? [...state.picked] : visible().map((r) => r.name);
}

// ── 繪製 ──

const CELL = { have: ["✓", "已下載"], missing: ["缺", "缺少"], pending: ["待", "尚未到公布時間"], skip: ["免", "不適用"] };
function cell(row, index) {
  const value = row.coverage[index];
  const tried = kind(row) !== "new" && !row.live; // 下載中還不能斷定缺少
  const [mark, label] = value === "missing" && !tried ? ["", "未下載"] : CELL[value];
  const style = value === "missing" ? (tried ? "gap" : "none") : value;
  return h("span", { className: `cell ${style}`, title: `${SLOTS[index]}：${label}`, role: "img", "aria-label": `${SLOTS[index]} ${label}` }, mark);
}

function rowNode(row) {
  const [text, tone] = status(row);
  return h("tr", {
    className: `row${row.name === state.open ? " open" : ""}`,
    onclick: (e) => {
      if (e.target.closest(".pick")) return;
      const slot = [...e.currentTarget.querySelectorAll(".cell")].indexOf(e.target);
      openDetail(row.name, slot + 1);
    },
  },
    h("td", { className: "pick" }, h("input", {
      type: "checkbox", checked: state.picked.has(row.name), "aria-label": `選取 ${row.name}`, id: `pick-${row.name}`,
      onclick: (e) => pickRow(row.name, e.target.checked, e.shiftKey),
    })),
    h("td", { className: "who" },
      h("button", { className: "star", id: `star-${row.name}`, "aria-pressed": String(row.favorite), "aria-label": `將 ${row.name} 設為常用`,
        title: row.favorite ? "從常用移除" : "加入常用",
        onclick: guard((e) => { e.stopPropagation(); return api("company/favorite", { name: row.name, on: !row.favorite }); }) }, icon("star")),
      h("button", { className: "name", id: `name-${row.name}` }, row.name, row.label && h("span", {}, row.label))),
    ...SLOTS.map((_, i) => h("td", { className: "q" }, cell(row, i))),
    h("td", { className: "n" }, row.files.length ? String(row.files.length) : ""),
    h("td", {}, h("span", { className: `status ${tone}` }, text)),
    h("td", { className: "t" }, row.last ? when(row.last.time) : ""));
}

function regionNode(region, rows) {
  const names = rows.map((r) => r.name);
  const count = names.filter((n) => state.picked.has(n)).length;
  return h("tr", { className: "region" },
    h("th", { className: "pick" }, h("input", {
      type: "checkbox", checked: count === names.length, indeterminate: count > 0 && count < names.length,
      "aria-label": `選取${region}全部公司`, id: `region-${region}`,
      onchange: (e) => pick(names, e.target.checked),
    })),
    h("th", { colspan: 5, scope: "rowgroup" }, region, h("span", {}, `${rows.length} 家`)),
    h("td", { className: "n" }), h("td"), h("td", { className: "t" }));
}

/** 按住 Shift 可一次勾選一段。 */
let anchor = null;
function pickRow(name, on, range) {
  const order = REGIONS.flatMap((region) => visible().filter((r) => r.region === region).map((r) => r.name));
  const [from, to] = [order.indexOf(anchor), order.indexOf(name)].sort((a, b) => a - b);
  anchor = name;
  pick(range && from >= 0 ? order.slice(from, to + 1) : [name], on);
}

function pick(names, on) {
  for (const name of names) state.picked[on ? "add" : "delete"](name);
  render();
}

const signature = (row) => JSON.stringify(
  [row, state.year, new Date().getDate(), state.picked.has(row.name), state.open === row.name, Boolean(state.settings.sec_contact)]);

/** 只更換內容有變的項目，其餘節點保留，滑鼠停留與焦點才不會閃動。items 為 [鍵, 內容特徵, 產生函式]。 */
function sync(parent, items) {
  const old = parent.known || new Map();
  parent.known = new Map(items.map(([key, sig, make]) => {
    const kept = old.get(key);
    return [key, kept?.sig === sig ? kept : { sig, node: make() }];
  }));
  const nodes = [...parent.known.values()].map((item) => item.node);
  const wanted = new Set(nodes);
  for (const node of [...parent.children]) if (!wanted.has(node)) node.remove();
  nodes.forEach((node, i) => { if (parent.children[i] !== node) parent.insertBefore(node, parent.children[i] || null); });
}

function render() {
  const focus = document.activeElement?.id;
  const rows = visible();
  sync($("rows"), REGIONS.flatMap((region) => {
    const group = rows.filter((r) => r.region === region);
    if (!group.length) return [];
    const picked = group.map((r) => state.picked.has(r.name));
    return [
      [region, JSON.stringify([group.map((r) => r.name), picked]), () => regionNode(region, group)],
      ...group.map((r) => [r.name, signature(r), () => rowNode(r)]),
    ];
  }));
  $("empty").hidden = rows.length > 0;
  $("empty").textContent = state.query ? `找不到「${state.query}」` : state.filter === "fav" ? "點公司名稱旁的星號，就會出現在這裡" : state.filter === "gap" ? "沒有缺漏" : "這裡沒有公司";
  const shown = rows.filter((r) => state.picked.has(r.name)).length;
  $("pickAll").checked = rows.length > 0 && shown === rows.length;
  $("pickAll").indeterminate = shown > 0 && shown < rows.length;

  const all = [...state.rows.values()];
  sync($("filters"), FILTERS.map(([key, text]) => {
    const count = String(key === "all" ? all.length : all.filter((r) => key === "fav" ? r.favorite : kind(r) === key).length);
    const on = String(state.filter === key);
    return [key, count + on, () => h("button", {
      id: `filter-${key}`, "aria-pressed": on, onclick: () => {
        state.filter = key;
        render();
        if (key === "all" || key === "fav") guard(() => api("prefs", { filter: key }))();
      },
    }, text, h("b", {}, count))];
  }));

  renderRun();
  renderReport();
  renderContact(all);
  renderYear();
  renderDetail();
  if (focus && document.activeElement?.id !== focus) $(focus)?.focus({ preventScroll: true });
}

function renderRun() {
  const run = state.run;
  $("idle").hidden = Boolean(run);
  $("running").hidden = !run;
  const names = targets();
  const picked = state.picked.size;
  $("clear").hidden = !picked;
  $("startText").textContent = picked ? `下載選取的 ${picked} 家`
    : names.length === state.rows.size ? `下載全部 ${names.length} 家` : `下載顯示的 ${names.length} 家`;
  $("start").disabled = !names.length;
  $("continuousText").textContent = `每 ${state.settings.interval_hours} 小時自動檢查`;
  document.title = run ? `${run.paused ? "已暫停 " : ""}${run.done}/${run.total}｜財報擷取系統` : "財報擷取系統";
  if (!run) return;
  const resting = run.continuous && run.done >= run.total;
  $("runText").textContent = run.stopping ? "正在停止…"
    : run.paused ? `已暫停：${run.year} 年 ${run.done}/${run.total} 家`
    : resting ? `已完成，${state.settings.interval_hours} 小時後再檢查`
    : `${run.year} 年 ${run.done}/${run.total} 家，新增 ${run.files} 個檔案`;
  const working = [...state.rows.values()].filter((r) => r.live === "working");
  $("runNow").textContent = working.length ? `正在處理 ${working.map((r) => r.label || r.name).join("、")}` : "";
  $("runBar").value = run.total ? run.done / run.total : 0;
  $("pause").textContent = run.paused ? "繼續" : "暫停";
  $("pause").disabled = run.stopping || resting;
  $("stop").disabled = run.stopping;
}

function renderContact(all) {
  const count = all.filter((r) => r.sources[0] === "edgar").length;
  $("contact").hidden = !state.prefs.welcomed || state.prefs.contact_later || Boolean(state.settings.sec_contact) || !count;
  $("contactCount").textContent = `${count} 家公司`;
}

/** 下載結束後的整理：新增了什麼、哪些需要處理，並直接給下一步。 */
const ADVICE = {
  contact: ["需要 SEC 信箱", "填寫信箱", () => openSettings()],
  retry: ["SEC 信箱已填好", "再試一次"],
  failed: ["部分檔案沒下載成功", "再試一次"],
  network: ["連不上網站", "再試一次"],
  busy: ["證交所暫時限制查詢，請晚點再試", "再試一次"],
  blocked: ["網站拒絕自動下載", ""],
  other: ["來源沒有提供完整財報", ""],
};
function renderReport() {
  const report = state.report;
  const box = $("report");
  box.hidden = !report || Boolean(state.run) || report.year !== state.year;
  if (box.hidden) return;
  const rows = report.names.map((n) => state.rows.get(n)).filter(Boolean);
  const drawn = JSON.stringify([rows.map(signature)]);
  if (box.drawn === drawn) return;
  box.drawn = drawn;
  const groups = {};
  for (const row of rows.filter((r) => kind(r) === "gap")) (groups[explain(row).code || "other"] ||= []).push(row);
  const fresh = rows.filter((r) => r.last?.added);
  const chips = (list) => h("span", { className: "chips" },
    ...list.slice(0, 8).map((r) => h("button", { onclick: () => openDetail(r.name) }, r.label || r.name)),
    list.length > 8 && h("button", { onclick: () => { state.filter = "gap"; render(); } }, `還有 ${list.length - 8} 家`));
  box.replaceChildren(
    h("header", {}, h("h2", { id: "reportTitle" }, report.files ? `下載完成，新增 ${report.files} 個檔案` : "檢查完成，沒有新檔案"),
      h("p", {}, `${rows.length} 家公司中，${rows.filter((r) => kind(r) === "done").length} 家齊全`),
      h("button", { className: "square", id: "closeReport", "aria-label": "關閉下載結果", onclick: () => { state.report = null; render(); } }, icon("close"))),
    h("ul", {},
      fresh.length && h("li", {}, h("strong", {}, `${fresh.length} 家有新檔案`), chips(fresh)),
      ...Object.keys(ADVICE).filter((code) => groups[code]).map((code) => {
        const [title, action, act] = ADVICE[code];
        const names = groups[code].map((r) => r.name);
        return h("li", { className: "todo" }, h("strong", {}, `${names.length} 家${title}`), chips(groups[code]),
          action && h("button", { onclick: act || guard(() => api("run", { names, year: state.year })) }, action));
      })));
}

function renderYear() {
  const latest = new Date().getFullYear();
  if (!$("year").options.length)
    for (let y = latest; y >= 2010; y--) $("year").append(h("option", { value: String(y) }, `${y} 年`));
  $("year").value = String(state.year);
  $("yearPrev").disabled = state.year <= 2010;
  $("yearNext").disabled = state.year >= latest;
}

// ── 明細 ──

const openDetail = guard(async (name, slot = 0) => {
  const changed = state.open !== name;
  state.open = name;
  if (changed) state.log = [];
  render();
  if (changed) $("detail").scrollTop = 0;
  if (slot) $(`slot-${slot}`)?.scrollIntoView({ block: "nearest" });
  const log = await api(`log?name=${encodeURIComponent(name)}`);
  if (state.open === name) { state.log = log; showLog(); }
});

function closeDetail() {
  const name = state.open;
  state.open = null;
  render();
  if (name) $(`name-${name}`)?.focus();
}

function when(stamp) {
  const date = new Date(stamp);
  const time = date.toLocaleTimeString("zh-TW", { hour: "2-digit", minute: "2-digit", hour12: false });
  const midnight = (d) => new Date(d.getFullYear(), d.getMonth(), d.getDate());
  const days = Math.round((midnight(new Date()) - midnight(date)) / 864e5);
  if (days === 0 || days === 1) return `${days ? "昨天" : "今天"} ${time}`;
  return `${date.getFullYear()}/${date.getMonth() + 1}/${date.getDate()} ${time}`;
}

function showLog() {
  const box = $("log");
  if (!box) return;
  const follow = box.scrollTop + box.clientHeight >= box.scrollHeight - 20;
  box.textContent = state.log.join("\n") || "還沒有紀錄";
  if (follow) box.scrollTop = box.scrollHeight;
}

function fileNode(row, file) {
  const query = new URLSearchParams({ name: row.name, file: file.file, token });
  const label = file.file.replace(`${row.name}_`, "");
  const move = async (period) => {
    await api("file/period", { name: row.name, file: file.file, period });
    toast(`已移到「${period ? SLOTS[period - 1] : "其他"}」`, () => api("file/period", { name: row.name, file: file.file, period: file.period }));
  };
  // 官網檔名常是流水號；有標題時以標題為主，檔名放第二行
  const title = file.title.replace(/^(?:pdf|下載|download|\s)+/i, "").trim();
  const useful = title.length > 5 && title.length < 160;
  return h("li", {},
    h("a", { href: `/api/file?${query}`, target: "_blank", rel: "noreferrer", title: file.file }, useful ? title : label, useful && h("small", {}, label)),
    h("button", { className: "square", "aria-label": `${label} 的更多動作`, title: "更多動作", onclick: (e) => openMenu(e.currentTarget, [
      ["在資料夾中顯示", () => api("reveal", { name: row.name, file: file.file })],
      ["季別不對？改為"],
      ...[...SLOTS, "其他"].map((slot, i) => [slot, () => move(i < 4 ? i + 1 : null), (file.period || 5) === i + 1]),
    ]) }, icon("more")));
}

/** 小選單。items 為 [文字, 動作, 是否為目前的選項]；沒有動作的是小標題。 */
function openMenu(button, items) {
  const menu = $("menu");
  menu.replaceChildren(...items.map(([text, act, current]) => act
    ? h("button", { role: current === undefined ? "menuitem" : "menuitemradio", "aria-checked": current === undefined ? undefined : String(current),
      onclick: () => { menu.hidePopover(); if (!current) guard(act)(); } }, text)
    : h("p", {}, text)));
  menu.showPopover();
  const from = button.getBoundingClientRect();
  const size = menu.getBoundingClientRect();
  menu.style.left = `${Math.max(8, Math.min(from.right - size.width, innerWidth - size.width - 8))}px`;
  menu.style.top = `${from.bottom + size.height + 12 > innerHeight ? Math.max(8, from.top - size.height - 4) : from.bottom + 4}px`;
  menu.querySelector("button")?.focus();
}
$("menu").onkeydown = (e) => {
  const step = { ArrowDown: 1, ArrowUp: -1 }[e.key];
  if (!step) return;
  e.preventDefault();
  const buttons = [...$("menu").querySelectorAll("button")];
  buttons[(buttons.indexOf(document.activeElement) + step + buttons.length) % buttons.length].focus();
};

async function setSkip(row, slots) {
  const before = row.coverage.flatMap((v, i) => (v === "skip" ? [i + 1] : []));
  await api("company/skip", { name: row.name, slots });
  toast(slots.length > before.length ? "已標為不適用，每一年都不再提醒" : "已恢復追蹤", () => api("company/skip", { name: row.name, slots: before }));
}

const skipped = (row) => row.coverage.flatMap((v, i) => (v === "skip" ? [i + 1] : []));

/** 明細上方的季別格；缺少或不適用的可以點開處理。 */
function quarterNode(row, i) {
  const value = row.coverage[i];
  if (value !== "missing" && value !== "skip") return h("div", {}, cell(row, i), SLOTS[i]);
  const actions = [[`加入 ${SLOTS[i]} 的檔案…`, () => chooseFiles(row.name, i + 1)],
    value === "skip" ? ["恢復追蹤", () => setSkip(row, skipped(row).filter((s) => s !== i + 1))]
      : ["標為不適用", () => setSkip(row, [...skipped(row), i + 1])]];
  return h("div", {}, h("button", { className: "slot", id: `quarter-${i}`, "aria-haspopup": "menu", onclick: (e) => openMenu(e.currentTarget, actions) }, cell(row, i)), SLOTS[i]);
}

// ── 手動加入檔案 ──

let chosen = null;
function chooseFiles(name, period = 0) {
  chosen = { name, period };
  $("fileInput").value = "";
  $("fileInput").click();
}
$("fileInput").onchange = guard(() => addFiles(chosen.name, [...$("fileInput").files], chosen.period));

async function addFiles(name, files, period = 0) {
  const pdfs = files.filter((f) => /\.pdf$/i.test(f.name));
  if (!pdfs.length) throw new Error("只能加入 PDF 檔");
  let unclear = 0;
  for (const file of pdfs) {
    const query = new URLSearchParams({ name, file: file.name, year: state.year, period: period || "" });
    const response = await fetch(`/api/file/add?${query}`, { method: "POST", headers: { "X-Token": token }, body: file });
    const data = await response.json();
    if (!response.ok) throw new Error(data.error);
    if (!data.period) unclear++;
  }
  toast(`已加入 ${pdfs.length} 個檔案` + (unclear ? `，其中 ${unclear} 個看不出季別，請從檔案選單指定` : ""));
}

{
  const panel = $("detail");
  const over = (e, on) => { if (e.dataTransfer?.types.includes("Files")) { e.preventDefault(); panel.classList.toggle("drop", on); } };
  panel.ondragover = (e) => over(e, true);
  panel.ondragleave = (e) => { if (!panel.contains(e.relatedTarget)) over(e, false); };
  panel.ondrop = guard((e) => { over(e, false); return addFiles(state.open, [...e.dataTransfer.files]); });
  // 拖到別處時瀏覽器會直接開啟檔案，整個介面就不見了
  for (const type of ["dragover", "drop"]) addEventListener(type, (e) => e.preventDefault());
}

function renderDetail() {
  const panel = $("detail");
  const row = state.rows.get(state.open);
  panel.hidden = $("scrim").hidden = !row;
  const drawn = row ? signature(row) + Boolean(state.run) : "";
  if (panel.drawn === drawn) return;
  panel.drawn = drawn;
  if (!row) return panel.replaceChildren();
  const logOpen = panel.querySelector("details")?.open;
  const scroll = panel.scrollTop;
  const busy = Boolean(state.run);
  const retry = h("button", { id: "retry", disabled: busy, title: busy ? "目前的下載結束後才能使用" : "", className: row.files.length && kind(row) === "done" ? "" : "primary",
    onclick: guard(() => api("run", { names: [row.name], year: state.year })) },
    kind(row) === "new" ? `下載 ${state.year} 年財報` : kind(row) === "done" ? "檢查新檔案" : "再試一次");
  const site = row.home && h("a", { href: row.home, target: "_blank", rel: "noreferrer" }, "開啟官網");
  const issue = !row.live && kind(row) === "gap" ? explain(row) : null;

  const groups = [...SLOTS, "其他"].map((title, i) => [title, row.files.filter((f) => (f.period || 5) === i + 1)]);
  panel.replaceChildren(...[
    h("header", {}, h("h2", {}, row.name, row.label && h("small", {}, row.label)),
      h("button", { className: "square", id: "closeDetail", "aria-label": "關閉明細", onclick: closeDetail }, icon("close"))),
    h("div", { className: "quarters" }, ...SLOTS.map((_, i) => quarterNode(row, i))),
    issue ? h("div", { className: "issue" },
      h("strong", {}, row.files.length && missing(row).length ? `缺 ${missing(row).join("、")}` : issue.short), h("p", {}, issue.text),
      h("div", { className: "buttons" },
        issue.contact ? h("button", { onclick: openSettings }, "填寫信箱") : null,
        h("button", { id: "addFile", onclick: () => chooseFiles(row.name) }, "加入檔案"),
        missing(row).length ? h("button", { id: "skipAll", onclick: guard(() => setSkip(row, [...skipped(row), ...missing(row).map((s) => SLOTS.indexOf(s) + 1)])) }, "標為不適用") : null)) : null,
    h("div", { className: "buttons" }, retry,
      row.files.length ? h("button", { onclick: guard(() => api("reveal", { name: row.name })) }, "開啟資料夾") : null,
      row.region === "自訂" ? h("button", { onclick: () => removeCompany(row.name), disabled: busy }, "移除公司") : null),
    ...groups.filter(([, files]) => files.length).flatMap(([title, files]) =>
      [h("h3", { id: `slot-${[...SLOTS, "其他"].indexOf(title) + 1}` }, title), h("ul", { className: "files" }, ...files.map((f) => fileNode(row, f)))]),
    h("h3", {}, "各年度"),
    h("div", { className: "years" }, ...row.years.map(([year, coverage]) => h("button", {
      id: `year-${year}`, "aria-pressed": String(year === state.year), onclick: guard(() => load(year)),
      "aria-label": `${year} 年，${coverage.filter((v) => v === "have").length} 季已有`,
    }, String(year), h("span", {}, ...coverage.map((v) => h("i", { className: v })))))),
    h("p", { className: "meta" }, `來源：${row.sources.map((s) => SOURCES[s]).join(" → ")}　`, site),
    row.last ? h("p", { className: "meta" }, `上次檢查：${when(row.last.time)}`) : null,
    h("details", { open: logOpen }, h("summary", {}, "下載過程"),
      row.last?.notes.length ? h("p", { className: "meta" }, row.last.notes.join("；")) : null, h("pre", { id: "log" })),
  ].filter(Boolean));
  panel.scrollTop = scroll;
  showLog();
}

function removeCompany(name) {
  $("removeTitle").textContent = `移除 ${name}？`;
  $("removeYes").onclick = guard(async () => {
    $("removeDialog").close();
    await api("company/remove", { name });
    toast(`已移除 ${name}`);
  });
  $("removeDialog").showModal();
}

// ── 對話框 ──

function resetAdd() {
  $("addResult").hidden = true;
  $("addAnyway").hidden = true;
}

const saveCompany = async () => {
  await api("company/add", { name: $("addName").value, url: $("addUrl").value });
  const name = $("addName").value.trim();
  $("addDialog").close();
  $("addForm").reset();
  toast(`已加入 ${name}`);
};

$("addForm").onsubmit = async (e) => {
  e.preventDefault();
  resetAdd();
  const button = $("addSubmit");
  const box = $("addResult");
  button.disabled = true;
  button.textContent = "測試中…";
  box.hidden = false;
  box.className = "result";
  box.textContent = "正在試著讀取這個網頁，最多約一分鐘。";
  try {
    const url = $("addUrl").value;
    const result = await api("company/check", { url, year: state.year });
    if (!$("addDialog").open || $("addUrl").value !== url) return;
    if (result.count) return await saveCompany();
    box.className = "result bad";
    box.textContent = result.blocked ? "這個網站拒絕自動存取，加入後可能抓不到檔案。"
      : `這個網頁上找不到 ${state.year} 年的財報。請確認網址，或換成列出財報檔案的那一頁。`;
    $("addAnyway").hidden = false;
  } catch (error) {
    box.className = "result bad";
    box.textContent = error.message;
  } finally {
    button.disabled = false;
    button.textContent = "測試並加入";
  }
};
$("addAnyway").onclick = guard(saveCompany);
$("addUrl").oninput = resetAdd;

const FIELDS = ["save_dir", "sec_contact", "workers", "interval_hours", "theme"];
const CHECKS = ["reports_only", "all_sources"];
function openSettings() {
  for (const key of FIELDS) $(key).value = state.settings[key];
  for (const key of CHECKS) $(key).checked = state.settings[key];
  $("use_browser").checked = state.settings.browser !== "never";
  $("settingsError").hidden = true;
  $("settingsDialog").showModal();
}
$("settingsForm").onsubmit = async (e) => {
  e.preventDefault();
  const changes = { browser: $("use_browser").checked ? "auto" : "never" };
  for (const key of FIELDS) changes[key] = $(key).value;
  for (const key of CHECKS) changes[key] = $(key).checked;
  try {
    await api("settings", changes);
    $("settingsDialog").close();
    toast(state.run ? "已儲存，下次下載時生效" : "已儲存");
  } catch (error) {
    $("settingsError").textContent = error.message;
    $("settingsError").hidden = false;
  }
};
for (const button of document.querySelectorAll("[data-pick]")) button.onclick = guard(async () => {
  button.disabled = true;
  try {
    const { path } = await api("pick_folder", {});
    if (path) $(button.dataset.pick).value = path;
  } finally { button.disabled = false; }
});

// ── 第一次使用 ──

function welcome() {
  const rows = [...state.rows.values()];
  $("regions").replaceChildren(...REGIONS.map((region) => [region, rows.filter((r) => r.region === region)]).filter(([, list]) => list.length)
    .map(([region, list]) => h("label", { className: "check" }, h("input", { type: "checkbox", value: region, checked: true }),
      h("span", {}, region, h("small", {}, `${list.length} 家，如${list.slice(0, 3).map((r) => r.label || r.name).join("、")}`)))));
  $("welcomeDir").value = state.settings.save_dir;
  $("welcomeDialog").showModal();
}
$("welcomeForm").onsubmit = async (e) => {
  e.preventDefault();
  const regions = [...$("regions").querySelectorAll("input:checked")].map((i) => i.value);
  try {
    if (!regions.length) throw new Error("請至少選一個地區");
    const email = $("welcomeEmail").value;
    await api("settings", { save_dir: $("welcomeDir").value, sec_contact: email });
    const some = regions.length < $("regions").children.length;
    const favorites = some ? [...state.rows.values()].filter((r) => regions.includes(r.region)).map((r) => r.name) : [];
    await api("prefs", { welcomed: true, contact_later: !email, favorites, filter: some ? "fav" : "all" });
    state.filter = some ? "fav" : "all";
    $("welcomeDialog").close();
    await load();
    $("start").focus();
  } catch (error) {
    $("welcomeError").textContent = error.message;
    $("welcomeError").hidden = false;
  }
};
$("welcomeSkip").onclick = () => $("welcomeDialog").close();
$("welcomeDialog").onclose = guard(async () => {
  if (state.prefs.welcomed) return;
  await api("prefs", { welcomed: true });
  await load();
});
$("saveLog").onclick = () => { location.href = `/api/log_file?token=${encodeURIComponent(token)}`; };

function showRelease(release) {
  $("release").hidden = !release;
  if (!release) return;
  $("release").textContent = `有新版本 ${release[0]}`;
  if (/^https:\/\/github\.com\//.test(release[1])) $("release").href = release[1];
}

// ── 事件 ──

$("openSettings").onclick = openSettings;
$("openAdd").onclick = () => { resetAdd(); $("addDialog").showModal(); };
$("openRoot").onclick = guard(() => api("reveal", {}));
for (const button of document.querySelectorAll("[data-close]")) button.onclick = () => button.closest("dialog").close();
$("contact").onsubmit = guard(async (e) => {
  e.preventDefault();
  await api("settings", { sec_contact: $("contactEmail").value });
  toast("已儲存信箱");
});
$("contactLater").onclick = guard(async () => { await api("prefs", { contact_later: true }); await load(); });
$("year").onchange = guard((e) => load(Number(e.target.value)));
$("yearPrev").onclick = guard(() => load(state.year - 1));
$("yearNext").onclick = guard(() => load(state.year + 1));
$("search").oninput = (e) => { state.query = e.target.value; render(); };
$("pickAll").onchange = (e) => pick(visible().map((r) => r.name), e.target.checked);
$("start").onclick = guard(async () => {
  await api("run", { names: targets(), year: state.year, continuous: $("continuous").checked });
  state.picked.clear();
});
$("clear").onclick = () => { state.picked.clear(); render(); };
$("scrim").onclick = closeDetail;
$("pause").onclick = guard(() => api("pause", { paused: !state.run?.paused }));
$("stop").onclick = guard(() => api("stop", {}));
addEventListener("keydown", (e) => {
  if (document.querySelector("dialog[open], #menu:popover-open")) return;
  const typing = e.target.matches("input:not([type=checkbox]), select");
  if (e.key === "/" && !typing) { e.preventDefault(); $("search").focus(); }
  if ((e.key === "ArrowDown" || e.key === "ArrowUp") && e.target.matches(".name")) {
    e.preventDefault();
    const names = [...document.querySelectorAll(".name")];
    const next = names[names.indexOf(e.target) + (e.key === "ArrowDown" ? 1 : -1)];
    next?.focus();
    if (next && state.open) next.click(); // 明細開著時跟著切換
  }
  if (e.key === "Escape") {
    if (e.target === $("search") && state.query) { $("search").value = state.query = ""; render(); }
    else if (state.open) closeDetail();
  }
});

// 財報通常隔年才齊全，年初時預設看前一年
addEventListener("focus", () => { if (state.prefs) renderRun(); });
const now = new Date();
guard(async () => { await load(now.getMonth() < 4 ? now.getFullYear() - 1 : now.getFullYear()); listen(); if (!state.prefs.welcomed) welcome(); })();
}
