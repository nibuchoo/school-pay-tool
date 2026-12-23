const V = "1", $ = s => document.querySelector(s);
const el = (t, p = {}, ...kids) => { const e = Object.assign(document.createElement(t), p); for (const [k, v] of Object.entries(p)) if (k.includes("-") || k === "role") e.setAttribute(k, v); e.append(...kids.flat().filter(k => k != null)); return e; };
const money = n => Number(n).toLocaleString("zh-TW");

/* ---------- 背景計算 ---------- */
const worker = new Worker(new URL(`./worker.js?v=${V}`, import.meta.url), { type: "module" });
const waiting = new Map(); let seq = 0, engine = "loading";
const call = (name, args, blob) => new Promise((ok, no) => { waiting.set(++seq, { ok, no }); worker.postMessage({ id: seq, name, args, blob }); });
const failed = m => { engine = "failed"; say("計算程式載入失敗，請檢查網路後重新整理。\n" + m, true); for (const w of waiting.values()) w.no(new Error("計算程式沒有載入成功，請重新整理網頁。")); waiting.clear(); };
worker.onerror = e => failed(e.message || "");
worker.onmessage = ({ data: d }) => {
  if (d.ready) { engine = "ready"; if ($("#status").dataset.k === "load") say("可以計算了。"); return; }
  if (d.failed) return failed(d.failed);
  const w = waiting.get(d.id); waiting.delete(d.id);
  d.error ? w.no(new Error(d.error)) : w.ok({ ...d.ok, file: d.file });
};
function say(t, err = false, k = "") { const s = $("#status"); s.textContent = t; s.className = err ? "err" : ""; s.dataset.k = k; }

/* 直接讀 rules.toml，不用等計算程式載完就能填資料；只取 "鍵" = 值，陣列略過 */
function readRules(text) {
  const o = {}; let cur = o;
  for (const line of text.split(/\r?\n/)) {
    const h = line.match(/^\s*\[(\w+)\]/); if (h) { cur = o[h[1]] = {}; continue; }
    const m = line.match(/^\s*(?:"([^"]+)"|(\w+))\s*=\s*(?:"([^"]*)"|(\d+(?:\.\d+)?))\s*(?:#.*)?$/); if (m) cur[m[1] ?? m[2]] = m[3] ?? Number(m[4]);
  }
  return o;
}

/* ---------- 資料 ---------- */
const COLS = {
  代課紀錄: ["日期", "請假老師", "代課老師", "假別", "節次", "請假事由", "指定付款"],
  超鐘點課表: ["老師", "星期", "節次", "經費來源", "起日", "迄日"],
  統整課: ["日期", "節次", "老師", "處室"], 不上課日: ["日期", "說明"], 手算對照: ["清冊", "姓名", "節數", "金額"] };
const TIPS = {
  代課紀錄: "一列填一位老師的一天，點選實際有課的節次。老師自己調課的，代課老師填「自行調課」。「指定付款」平常留空，要改變預設的公付或自付時才選。",
  超鐘點課表: "填每位老師每週固定的超鐘點，工具會依月份算出次數。老師請假的那一節會改付給代課老師。學期中才開始或結束的，才需要填起日、迄日。",
  統整課: "填行政老師這個月實際上的統整主題課。",
  不上課日: "填平日沒有上課的日子，例如國定假日、校慶補假。週六、週日不用填。",
  手算對照: "選填。想核對時，把手算的節數和金額填進來，計算後會列出不符的地方。清冊名稱要和計算結果的名稱相同。" };
const NAMES = { 手算對照: "手算對照（選填）" };
const blankRow = n => Object.fromEntries(COLS[n].map(c => [c, ""]));
const filled = r => Object.values(r).some(v => String(v).trim());
let data = {}, tab = "代課紀錄", rules = null, base = readRules(await (await fetch(new URL(`../rules.toml?v=${V}`, import.meta.url))).text()), result = null, dirty = false, flags = {};
const reset = () => { for (const n in COLS) data[n] = [blankRow(n), blankRow(n), blankRow(n)]; };
reset();
const ym = () => [Number($("#year").value) + 1911, Number($("#month").value)];
const clean = () => { const o = {}; for (const n in COLS) { const a = [...data[n]]; while (a.length && !filled(a.at(-1))) a.pop(); o[n] = a; } return o; };
function changed() { dirty = true; flags = {}; if (result) { $("#result").classList.add("stale"); const b = $("#download"); if (b) b.disabled = true; say("資料改過了，請重新按「計算」。"); result = null; } drawTabs(); }

/* 貼上 Excel 內容時的寫法整理；最後仍由 pay.py 檢查 */
const half = s => String(s).normalize("NFKC").trim();
function asDate(s) { const m = half(s).replace(/\(.*\)$/, "").match(/^(?:(\d{2,4})[-/.年])?(\d{1,2})[-/.月](\d{1,2})日?(?:\s.*)?$/); if (!m) return half(s); let y = m[1] ? +m[1] : ym()[0]; if (y < 1911) y += 1911; const t = `${y}-${m[2].padStart(2, 0)}-${m[3].padStart(2, 0)}`, d = new Date(t + "T00:00Z"); return !isNaN(d) && d.toISOString().startsWith(t) ? t : half(s); }
function asPeriods(s) { const max = base.max_period ?? 7, out = new Set(); for (const p of half(s).replace(/[第節\s]/g, "").replace(/[~～–]/g, "-").split(/[,、;.]/)) { const m = p.match(/^([1-9])(?:-([1-9]))?$/); if (!m) return null; const b = +(m[2] ?? m[1]); if (+m[1] > b || b > max) return null; for (let i = +m[1]; i <= b; i++) out.add(i); } return [...out].sort(); }
const tidy = (c, v) => { v = half(v); if (!v) return ""; if (/日期|起日|迄日/.test(c)) return asDate(v); if (c === "星期") return v.replace(/^(星期|禮拜|週|周)/, "").replace(/^[1-5]$/, d => "一二三四五"[d - 1]); if (c === "節次") return asPeriods(v)?.join(",") ?? v; return v; };

/* ---------- 表格 ---------- */
function drawTabs() {
  $(".tabs").replaceChildren(...Object.keys(COLS).map(n => {
    const c = data[n].filter(filled).length, bad = Object.values(flags[n] ?? {}).filter(x => x === "e").length;
    return el("button", { type: "button", role: "tab", "aria-selected": String(n === tab), "aria-controls": "panel", tabIndex: n === tab ? 0 : -1, onclick: () => show(n),
      onkeydown: e => { const k = Object.keys(COLS), d = { ArrowRight: 1, ArrowLeft: -1 }[e.key]; if (d) { show(k[(k.indexOf(n) + d + k.length) % k.length]); $(".tabs [aria-selected=true]").focus(); } } },
      NAMES[n] ?? n, c ? el("span", { className: "n" }, `${c} 列`) : null, bad ? el("span", { className: "n bad" }, `${bad} 列要改`) : null); }));
}
function show(n) { tab = n; drawTabs(); drawGrid(); }
function lists() {
  const people = new Set(["自行調課"]), funds = new Set(["教育部", "薪傳"]), off = new Set(["教務處", "學務處", "總務處", "輔導室"]);
  for (const n in data) for (const r of data[n]) { for (const c of ["請假老師", "代課老師", "老師", "姓名"]) if (r[c]) people.add(r[c]); if (r.經費來源) funds.add(r.經費來源); if (r.處室) off.add(r.處室); }
  return { people, funds, off, books: new Set((result?.registers ?? lastBooks).map(b => b.book ?? b)) };
}
let lastBooks = [];
function drawGrid() {
  const cols = COLS[tab], L = lists();
  $("#tip").textContent = TIPS[tab]; $("#addHoliday").hidden = tab !== "不上課日";
  const dl = Object.entries(L).map(([k, s]) => el("datalist", { id: "dl-" + k }, [...s].map(v => el("option", { value: v }))));
  const body = data[tab].map((r, i) => {
    const f = flags[tab]?.[i + 1];
    return el("tr", { className: f ? "flag" + (f === "t" ? " tipped" : "") : "" }, el("td", { className: "no" }, String(i + 1)), cols.map(c => cell(r, i, c)),
      el("td", { className: "del" }, el("button", { type: "button", "aria-label": `刪除第 ${i + 1} 列`, onclick: () => { data[tab].splice(i, 1); if (!data[tab].length) data[tab].push(blankRow(tab)); changed(); drawGrid(); } }, "刪除")));
  });
  $("#grid").replaceChildren(...dl, el("table", {}, el("thead", {}, el("tr", {}, el("th", {}, ""), cols.map(c => el("th", { scope: "col" }, c)), el("th", {}, ""))), el("tbody", {}, body)));
}
const LIST = { 請假老師: "people", 代課老師: "people", 老師: "people", 姓名: "people", 經費來源: "funds", 處室: "off", 清冊: "books" };
function cell(r, i, c) {
  const td = el("td", { "data-l": c }), label = `第 ${i + 1} 列 ${c}`, v = r[c] ?? "";
  const set = x => { r[c] = x; changed(); };
  if (c === "節次") {
    td.className = "wide"; const on = new Set(asPeriods(v) ?? []), raw = v && !asPeriods(v) ? el("span", { className: "raw" }, `看不懂「${v}」，請點選節次`) : null;
    td.append(el("div", { className: "periods", role: "group", "aria-label": label }, Array.from({ length: base.max_period ?? 7 }, (_, k) => { const p = k + 1; return el("button", { type: "button", "aria-pressed": String(on.has(p)), "aria-label": `第 ${p} 節`, onclick: e => { on.has(p) ? on.delete(p) : on.add(p); e.currentTarget.setAttribute("aria-pressed", String(on.has(p))); raw?.remove(); set([...on].sort().join(",")); } }, String(p)); })));
    if (raw) td.append(raw);
  } else if (/日期|起日|迄日/.test(c)) {
    const ok = !v || /^\d{4}-\d\d-\d\d$/.test(v), raw = ok ? null : el("span", { className: "raw" }, `看不懂「${v}」，請重選`), [y, m] = ym();
    const inp = el("input", { type: "date", value: ok ? v : "", "aria-label": label, onchange: e => { raw?.remove(); set(e.target.value); } });
    if (c === "日期") { const p = `${y}-${String(m).padStart(2, 0)}`; inp.min = p + "-01"; inp.max = `${p}-${new Date(y, m, 0).getDate()}`; }
    td.append(inp); if (raw) td.append(raw);
  } else if (["假別", "指定付款", "星期"].includes(c)) {
    const o = { 假別: Object.keys(base.leave ?? {}), 指定付款: ["公付", "自付"], 星期: [..."一二三四五"] }[c];
    td.append(el("select", { "aria-label": label, onchange: e => set(e.target.value) }, el("option", { value: "" }, c === "指定付款" ? "照預設" : "請選擇"), (v && !o.includes(v) ? [v, ...o] : o).map(x => el("option", { value: x, selected: x === v }, x))));
  } else {
    const inp = el("input", { type: "text", value: v, "aria-label": label, autocomplete: "off", inputMode: /節數|金額/.test(c) ? "decimal" : "text", oninput: e => set(e.target.value) });
    if (LIST[c]) inp.setAttribute("list", "dl-" + LIST[c]);
    td.append(inp);
  }
  td.addEventListener("paste", e => {
    const t = e.clipboardData.getData("text"); if (!/[\t\n]/.test(t.trimEnd())) return; e.preventDefault();
    const cols = COLS[tab], at = cols.indexOf(c), rows = t.replace(/\r/g, "").replace(/\n+$/, "").split("\n").map(x => x.split("\t"));
    rows.forEach((cells, k) => { data[tab][i + k] ??= blankRow(tab); cells.slice(0, cols.length - at).forEach((x, j) => data[tab][i + k][cols[at + j]] = tidy(cols[at + j], x)); });
    changed(); drawGrid(); say(`已貼上 ${rows.length} 列。`);
  });
  td.addEventListener("keydown", e => { if (e.key === "Enter" && e.target.tagName === "INPUT") { e.preventDefault(); if (i === data[tab].length - 1) { data[tab].push(blankRow(tab)); drawGrid(); } focusCell(i + 1, COLS[tab].indexOf(c)); } });
  return td;
}
const focusCell = (row, col = 0) => $(`#grid tbody tr:nth-child(${row + 1}) td:nth-child(${col + 2})`)?.querySelector("input,select,button")?.focus();

/* ---------- 匯入、匯出 ---------- */
function save(bytes, name) { const u = URL.createObjectURL(new Blob([bytes], { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" })), a = el("a", { href: u, download: name }); document.body.append(a); a.click(); a.remove(); setTimeout(() => URL.revokeObjectURL(u), 5000); }
const tag = () => `${$("#year").value}-${$("#month").value.padStart(2, 0)}`;
const guard = f => async (...a) => { try { await f(...a); } catch (e) { say(e.message, true); } };
async function load(buf, what) {
  if (Object.values(data).some(a => a.some(filled)) && dirty && !confirm("匯入會取代目前填的資料，要繼續嗎？")) return;
  say("讀取中…"); const got = await call("parse", [ym()[0]], new Uint8Array(buf)); delete got.file;
  const cnt = {}; for (const n of ["代課紀錄", "統整課"]) for (const r of got[n]) { const m = r.日期.match(/^(\d{4})-(\d\d)/); if (m) cnt[m[0]] = (cnt[m[0]] ?? 0) + 1; }
  const top = Object.entries(cnt).sort((a, b) => b[1] - a[1])[0]?.[0]; let moved = "";
  if (top) { const [y, m] = top.split("-").map(Number); if (y !== ym()[0] || m !== ym()[1]) { setMonth(y, m); moved = `結算月份已改成 ${y - 1911} 年 ${m} 月。`; } }
  for (const n in COLS) data[n] = got[n].length ? got[n] : [blankRow(n)];
  changed(); dirty = false; result = null; $("#result").hidden = true; show("代課紀錄"); say(`${what}，共 ${Object.values(got).reduce((s, a) => s + a.length, 0)} 列。${moved}`);
}
$("#upload").onclick = () => $("#file").click();
$("#file").onchange = guard(async e => { const f = e.target.files[0]; e.target.value = ""; if (f) { if (!/\.xlsx$/i.test(f.name)) throw new Error("只能匯入 .xlsx 檔。舊的 .xls 請先用 Excel 另存成 .xlsx。"); await load(await f.arrayBuffer(), `已匯入「${f.name}」`); } });
$("#sample").onclick = guard(async () => { const r = await fetch("範例輸入.xlsx"); if (!r.ok) throw new Error("範例載入失敗，請檢查網路。"); await load(await r.arrayBuffer(), "已載入假資料範例，裡面故意放了兩筆錯誤"); });
$("#saveInput").onclick = guard(async () => { say("存檔中…"); save((await call("export", [clean(), rules, ym()[0]])).file, `鐘點費資料_${tag()}.xlsx`); dirty = false; say("已存成 Excel。下次按「從 Excel 匯入」就能接著填。"); });
$("#blank").onclick = guard(async () => { say("準備中…"); save((await call("export", [{}, rules, ym()[0]])).file, "鐘點費空白表格.xlsx"); say("已下載空白表格。填好後按「從 Excel 匯入」。"); });
$("#addRow").onclick = () => { data[tab].push(blankRow(tab)); drawGrid(); focusCell(data[tab].length - 1); };
$("#clearSheet").onclick = () => { if (data[tab].some(filled) && !confirm(`要清空「${tab}」嗎？其他頁不受影響。`)) return; data[tab] = [blankRow(tab)]; changed(); drawGrid(); };
function addHolidays() {
  const p = `${ym()[0]}-${String(ym()[1]).padStart(2, 0)}`, have = new Set(data.不上課日.map(r => r.日期)), add = Object.entries(base.holidays ?? {}).filter(([d]) => d.startsWith(p) && !have.has(d));
  data.不上課日 = [...data.不上課日.filter(filled), ...add.map(([日期, 說明]) => ({ 日期, 說明 }))]; if (!data.不上課日.length) data.不上課日.push(blankRow("不上課日"));
  if (add.length) changed(); drawTabs(); drawGrid(); return add.length;
}
$("#addHoliday").onclick = () => { const n = addHolidays(), y = ym()[0], known = Object.keys(base.holidays ?? {}).some(d => d.startsWith(y)); if (n) say(`已帶入 ${n} 天國定假日，請再補上學校自己的停課日。`); else say(known ? "這個月沒有其他落在平日的國定假日。" : "沒有這一年的國定假日資料，請自行填寫。"); };

/* ---------- 計算結果 ---------- */
$("#calc").onclick = guard(async () => {
  const b = $("#calc"); if (!Object.values(clean()).some(a => a.length)) throw new Error("還沒有資料。請先填一列，或按「看範例」。");
  b.disabled = true; say(engine === "ready" ? "計算中…" : "計算程式還在載入，完成後會自動開始…");
  try { const [y, m] = ym(), r = await call("run", [clean(), rules, y, m]); result = r; lastBooks = r.registers.map(x => x.book); flags = {};
    for (const x of r.issues) { const k = x.where.match(/^(.+) 第(\d+)列$/); if (k) { (flags[k[1]] ??= {}); if (flags[k[1]][k[2]] !== "e") flags[k[1]][k[2]] = x.level === "錯誤" ? "e" : "t"; } }
    drawTabs(); drawGrid(); drawResult(r, y, m); say("計算完成。");
  } finally { b.disabled = false; }
});
function goTo(n, row) { show(n); $("#panel").scrollIntoView({ block: "start" }); if (row) { focusCell(row - 1); $(`#grid tbody tr:nth-child(${row})`)?.scrollIntoView({ block: "center" }); } }
const tbl = (head, rows, num = [], bad = () => false) => el("div", { className: "scroll" }, el("table", { className: "out" }, el("thead", {}, el("tr", {}, head.map((h, i) => el("th", { scope: "col", className: num.includes(i) ? "num" : "" }, h)))), el("tbody", {}, rows.map(r => el("tr", { className: bad(r) ? "bad" : "" }, r.map((v, i) => el("td", { className: num.includes(i) ? "num" : String(v).length > 16 ? "long" : "" }, num.includes(i) ? money(v) : String(v))))))));
function drawResult(r, y, m) {
  const errs = r.issues.filter(x => x.level === "錯誤").length, tips = r.issues.length - errs, box = $("#result");
  const act = x => { const k = x.where.match(/^(.+) 第(\d+)列$/);
    if (k) return el("button", { type: "button", onclick: () => goTo(k[1], +k[2]) }, "去修改");
    if (x.where === "不上課日") return el("button", { type: "button", onclick: () => { addHolidays(); goTo("不上課日"); say("已帶入國定假日，請重新按「計算」。"); } }, "帶入國定假日");
    return null; };
  const wrong = r.compare.filter(x => x.at(-1) === "不符").length;
  box.classList.remove("stale"); box.hidden = false;
  box.replaceChildren(...[
    el("div", { className: "sum" }, el("div", {}, el("h2", { id: "h-result" }, `${y - 1911} 年 ${m} 月結果`), el("p", { className: "amt" }, `${money(r.amount)} 元`), el("p", {}, `共 ${money(r.periods)} 節，${r.registers.length} 份清冊`)),
      el("div", { className: "stamp" + (errs ? " no" : "") }, errs ? `有 ${errs} 筆錯誤` : "沒有錯誤", el("br"), errs ? "先不要送核" : tips ? `還有 ${tips} 項要確認` : "請核對後送核")),
    el("div", { className: "dl" }, el("button", { type: "button", id: "download", className: errs ? "" : "primary", onclick: () => save(r.file, `核銷結果_${y - 1911}-${String(m).padStart(2, 0)}${errs ? "_有錯誤待修正" : ""}.xlsx`) }, "下載清冊 Excel"), el("p", {}, "內含核銷檢查表、各份請領清冊、個人彙總和自付應收。")),
    ...(r.issues.length ? [el("h3", {}, "待確認"), el("ul", { className: "issues" }, r.issues.map(x => el("li", { className: x.level === "錯誤" ? "e" : "" }, el("b", {}, x.level), el("span", {}, `${x.where}：${x.msg}`), act(x))))] : []),
    ...(r.compare.length ? [el("h3", {}, wrong ? `手算對照：${wrong} 筆不符` : "手算對照：全部相符"), tbl(["清冊", "姓名", "工具節數", "手算節數", "工具金額", "手算金額", "差額", "結果"], r.compare, [2, 3, 4, 5, 6], x => x.at(-1) === "不符")] : []),
    ...(r.registers.length ? [el("h3", {}, "請領清冊"), ...r.registers.map(b => el("details", {}, el("summary", {}, el("span", {}, b.book), el("span", { className: "r" }, `${b.rows.reduce((s, x) => s + x.count, 0)} 節，${money(b.rows.reduce((s, x) => s + x.amount, 0))} 元`)), tbl(["姓名", "日期（節次）", "節數", "單價", "金額", "備註"], b.rows.map(x => [x.name, x.when, x.count, x.rate, x.amount, x.note]), [2, 3, 4]))),
      el("h3", {}, "個人應領"), tbl(["姓名", "節數", "金額"], r.people, [1, 2])] : []),
    el("h3", {}, "這個工具不會算、但每月要核銷的項目"), el("ul", { className: "manual" }, Object.entries(r.manual).flatMap(([k, a]) => a.map(x => el("li", {}, x === k || x.startsWith(k) ? x : `${k}：${x}`))))]);
  box.scrollIntoView({ block: "start" }); box.focus({ preventScroll: true });
}

/* ---------- 設定 ---------- */
const KEY = "school-pay-tool-rules", store = { get: () => { try { return JSON.parse(localStorage.getItem(KEY)) ?? {}; } catch { return {}; } }, set: v => { try { localStorage.setItem(KEY, JSON.stringify(v)); } catch { /* 無痕模式不能存就算了 */ } } };
rules = store.get(); $("#school").value = rules.school_name ?? "";
$("#school").oninput = e => { rules.school_name = e.target.value.trim(); store.set(rules); changed(); };
function setMonth(y, m) { const s = $("#year"), r = y - 1911; if (![...s.options].some(o => +o.value === r)) s.append(el("option", { value: r }, `${r} 年`)); s.value = r; $("#month").value = m; }
{ const now = new Date(), d = now.getDate() <= 15 ? new Date(now.getFullYear(), now.getMonth() - 1, 1) : now, r = d.getFullYear() - 1911;
  for (let k = r - 1; k <= r + 1; k++) $("#year").append(el("option", { value: k }, `${k} 年`)); for (let k = 1; k <= 12; k++) $("#month").append(el("option", { value: k }, `${k} 月`)); setMonth(d.getFullYear(), d.getMonth() + 1);
  $("#year").onchange = $("#month").onchange = () => { const was = dirty; changed(); dirty = was; drawGrid(); }; }
function drawRules(o) {
  const num = (k, v, t = k) => el("label", {}, t, el("input", { type: "number", min: 0, step: 1, required: true, value: v, name: k }));
  $("#rulesBody").replaceChildren(el("h3", {}, "每節單價（元）"), el("div", { className: "rgrid" }, num("代課費", o.rates?.代課費 ?? base.rates.代課費), num("統整課", o.rates?.統整課 ?? base.rates.統整課), 
      [...new Set([...lists().funds])].map(f => num(`超鐘點：${f}`, o.overtime_rates?.[f] ?? base.overtime_rates[f] ?? o.rates?.超鐘點費 ?? base.rates.超鐘點費)),
      num("超鐘點費", o.rates?.超鐘點費 ?? base.rates.超鐘點費, "超鐘點：其他來源")),
    el("h3", {}, "各假別的代課費由誰付"), el("div", { className: "rgrid" }, Object.entries(base.leave).map(([k, v]) => el("label", {}, k, el("select", { name: "假:" + k }, ["公付", "自付"].map(x => el("option", { value: x, selected: x === (o.leave?.[k] ?? v) }, x)))))));
}
$("#openRules").onclick = () => { drawRules(rules); $("#rules").returnValue = ""; $("#rules").showModal(); };
$("#closeRules").onclick = () => $("#rules").close(); $("#resetRules").onclick = () => drawRules({});
$("#rules").onclose = () => { if ($("#rules").returnValue !== "ok") return; const o = { school_name: rules.school_name, rates: {}, leave: {}, overtime_rates: {} };
  for (const i of $("#rulesBody").querySelectorAll("input,select")) { const n = i.name; if (n.startsWith("假:")) { if (i.value !== base.leave[n.slice(2)]) o.leave[n.slice(2)] = i.value; } else if (n.startsWith("超鐘點：")) o.overtime_rates[n.slice(4)] = +i.value; else o.rates[n] = +i.value; }
  for (const f in o.overtime_rates) if (o.overtime_rates[f] === o.rates.超鐘點費 && !(f in base.overtime_rates)) delete o.overtime_rates[f];
  rules = o; store.set(rules); changed(); say("設定已儲存。"); };

addEventListener("beforeunload", e => { if (dirty) e.preventDefault(); });
say("計算程式載入中，第一次約需幾秒到半分鐘，可以先填資料。", false, "load"); drawTabs(); drawGrid();
