/* Word 頁面助手：畫面 */
const $ = s => document.querySelector(s), E = Engine;
const COL = ["#6b3fa0", "#b37a00", "#9a63cc", "#8a6400", "#43257a", "#c98a00", "#7d5ba6", "#6e5200"];   // 紫、黃交錯，相鄰版面一眼可分
/* 縮圖大小：[長邊 px, 顯示字數]，字的大小固定 */
const SZ = { s: [44, 30], m: [64, 60], l: [118, 260], x: [320, 1600] };
const CM = 28.3465, cm = pt => Math.round(pt / CM * 100) / 100;
const UNDO = /Mac/.test(navigator.platform) ? "Cmd+Z" : "Ctrl+Z";
const VER = "1.5.3";
/* 圖示：每個功能一個，線條風格一致 */
const IC = {
  pages: '<rect x="3" y="3" width="9" height="12"/><path d="M8 18h9V7"/>', para: '<path d="M3 4h14M7 8h10M3 12h14M3 16h9"/>', style: '<path d="M4 16 9 4l5 12M6 12h6M15 16h3"/>', check: '<circle cx="9" cy="9" r="5.5"/><path d="m13 13 4 4"/>',
  reload: '<path d="M16 10a6 6 0 1 1-2-4.5M16 3v3.5h-3.5"/>', open: '<path d="M3 6h7L6.5 11z" fill="currentColor"/><path d="M12 8h5M6.500 14H17M6.500 17H17"/>', shut: '<path d="M4 3v7l5-3.500z" fill="currentColor"/><path d="M12 6.500h5"/><path d="M4 12v6l4.500-3z" fill="currentColor"/><path d="M12 15h5"/>', here: '<path d="M4 2.500v5l3.500-2.500z" fill="currentColor"/><path d="M10 5h7"/><path d="M3 10h5l-2.500 3.500z" fill="currentColor"/><path d="M10 11h7M10 14h7M10 17h5"/>',
  land: '<rect x="2.500" y="5" width="15" height="10"/><path d="m11 8 2.500 2-2.500 2M6 10h7"/>', port: '<rect x="5" y="2.500" width="10" height="15"/><path d="m8 11 2 2.500 2-2.500M10 6v7"/>', margin: '<rect x="3" y="2.500" width="14" height="15"/><path d="M6.500 2.500v15M13.500 2.500v15M3 6h14M3 14h14" stroke-dasharray="1.500 1.500"/>',
  iso: '<rect x="6" y="6" width="8" height="8"/><path d="M2 3h16M2 17h16" stroke-dasharray="2 2"/>', pin: '<path d="M3 3h14M10 17V7M6.500 10 10 6.500l3.500 3.500"/>', ok: '<path d="m4 10.500 4 4 8-9"/>', no: '<path d="m5 5 10 10M15 5 5 15"/>', one: '<rect x="6" y="4" width="8" height="12" fill="currentColor" fill-opacity=".25"/>', all: '<rect x="2" y="5" width="6" height="9"/><rect x="12" y="5" width="6" height="9"/><path d="M8 9.500h4"/>',
  Left: '<path d="M3 4h14M3 8h9M3 12h14M3 16h9"/>', Centered: '<path d="M3 4h14M5.500 8h9M3 12h14M5.500 16h9"/>', Right: '<path d="M3 4h14M8 8h9M3 12h14M8 16h9"/>', Justified: '<path d="M3 4h14M3 8h14M3 12h14M3 16h14"/>',
  first: '<path d="M8 4h9M3 8h14M3 12h14M3 16h14M2.500 2.500 5 4 2.500 5.500z"/>', left: '<path d="M8 4h9M8 8h9M8 12h9M8 16h9M2.500 7.500 5 10l-2.500 2.500z"/>', right: '<path d="M3 4h9M3 8h9M3 12h9M3 16h9M17.500 7.500 15 10l2.500 2.500z"/>', before: '<path d="M3 11h14M3 15h14M10 8V2.500M8 4.500l2-2 2 2"/>', after: '<path d="M3 5h14M3 9h14M10 12v5.500M8 15.500l2 2 2-2"/>', line: '<path d="M8 4h9M8 10h9M8 16h9M4 4v12M2.500 5.500 4 4l1.500 1.500M2.500 14.500 4 16l1.500-1.500"/>',
  twd: '<path d="M5 7h10l-5 7z" fill="currentColor"/>', twr: '<path d="M7 5v10l7-5z" fill="currentColor"/>',
  note: '<path d="M4 16l1-4 8.500-8.500 3 3L8 15z"/>', mpage: '<path d="M2 10h16" stroke-dasharray="3 2.500"/><path d="M5 3v3h10V3M5 17v-3h10v3"/>', msec: '<path d="M2 8h16M2 12h16"/><path d="M5 2v3h10V2M5 18v-3h10v3"/>', mcont: '<path d="M2 8h16M2 12h16" stroke-dasharray="3 2.500"/>',
  blank: '<rect x="5" y="2.500" width="10" height="15" stroke-dasharray="2 2"/>', enter: '<path d="M16 4v7H5M8 8l-3 3 3 3"/>', table: '<rect x="3" y="4" width="14" height="12"/><path d="M3 8h14M10 4v12M3 12h14"/>', float: '<rect x="3" y="4" width="14" height="12"/><path d="m4 15 4-5 3 3 2-2 4 4"/>', go: '<circle cx="10" cy="10" r="5"/><path d="M10 2v4M10 14v4M2 10h4M14 10h4"/>'
};
const ic = k => `<svg class="ic" viewBox="0 0 20 20" aria-hidden="true">${IC[k]}</svg>`;
const S = { size: "m", shut: new Set(), follow: true, hold: 0, noting: false, fold: "", mark: null, sty: null, fs: 10, full: false, scan: null, base: null, sel: 0, scope: "page", tab: "pages", busy: false, ask: false, margin: false, handlers: [], timer: 0 };
const esc = t => String(t).replace(/[&<>"]/g, c => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" }[c]));
const letter = i => (i >= 26 ? String.fromCharCode(64 + Math.floor(i / 26)) : "") + String.fromCharCode(65 + i % 26);
const span = s => s.start === s.end ? "第 " + s.start + " 頁" : "第 " + s.start + "–" + s.end + " 頁";

function say(t, warn) { const m = $("#msg"); m.hidden = !t; m.textContent = t || ""; m.className = warn ? "warn" : ""; }

async function go(fn, quiet) {
  if (S.busy) { if (quiet) return; for (let i = 0; S.busy && i < 200; i++) await new Promise(r => setTimeout(r, 100)); if (S.busy) return; }
  S.busy = true; if (!quiet) document.body.classList.add("busy");
  try { return await Word.run(fn); }
  catch (e) {
    if (e instanceof E.Stop) say(e.message, true);
    else if (!quiet) { console.error(e); say("Word 沒有完成這個動作，文件可能只改了一部分，請按 " + UNDO + " 復原。\n（" + (e.code || "") + " " + (e.message || e) + "）", true); }
  } finally { S.busy = false; document.body.classList.remove("busy"); }
}

/* ---------- 頁面 ---------- */
function drawMap() {
  const s = S.scan; if (!s) return;
  const seen = {}, wide = Math.max(120, Math.min(300, $("#top").clientWidth - 2.2 * S.fs - 30));   // 特大：配合面板寬度，右側留給分頁分節圖示
  $("#map").innerHTML = s.sections.map(q => {
    const mine = s.pages.filter(p => p.secs[0] === q.i);
    // 用版面開頭的文字記住摺疊狀態，前面新增版面時才不會錯位
    const t0 = (mine[0] ? mine[0].text : "").replace(/\s+/g, "").slice(0, 40); seen[t0] = (seen[t0] || 0) + 1; q.key = t0 + "#" + seen[t0];
    const shut = S.shut.has(q.key);
    return `<div class="sec" data-sec="${q.i}" style="--c:${COL[q.i % COL.length]}"><div class="sech"><button class="tw" data-tw="${q.i}" aria-expanded="${!shut}" title="${shut ? "展開" : "摺疊"}這個版面">${ic(shut ? "twr" : "twd")}<b>版面 ${letter(q.i)}</b></button><span class="sub">${span(q)}・${q.orientation === "Landscape" ? "橫式" : "直式"}${q.cont ? "・與前一版面同頁" : ""}</span>${noteBtn(q)}</div><div class="pages"${shut ? " hidden" : ""}>` +
      mine.map(p => {
        const [px, len] = SZ[S.size], k = Math.min(px / Math.max(p.w, p.h), wide / p.w), t = p.text.replace(/\s+/g, " ").trim().slice(0, len);
        return `<div class="pgw"><button class="pg${p.blank ? " blank" : ""}" data-n="${p.n}" aria-pressed="${p.n === S.sel}" aria-label="第 ${p.n} 頁"><span class="sheet" style="width:${p.w * k | 0}px;height:${p.h * k | 0}px">${p.blank ? "空白頁" : esc(t)}</span>${p.n}</button><span class="mk">${(p.marks || []).map(m => `<button data-mt="${m.t}" data-mk="${m.k}" title="${MK[m.t]}，點一下跳過去" aria-label="第 ${p.n} 頁的${MK[m.t]}">${ic("m" + m.t)}</button>`).join("")}</span></div>`;
      }).join("") + "</div></div>";
  }).join("") + (s.orphans || []).map(o => `<div class="card"><b>找不到版面的備註</b><p>${esc(o.text)}</p><p class="sub">原本所在的段落已被刪除。</p><button data-drop="${o.id}">${ic("no")}刪除這則備註</button></div>`).join("");
  markSec(); drawAct();
}
/* 目前頁所在的版面標題加底色，摺疊時也看得出來 */
function markSec() {
  const p = S.scan && S.scan.pages[S.sel - 1];
  document.querySelectorAll(".sec").forEach(x => x.classList.toggle("on", !!p && +x.dataset.sec === p.secs[0]));
  const a = $("#shutall"), all = S.scan && S.scan.sections.every(q => S.shut.has(q.key));
  a.innerHTML = ic(all ? "twr" : "twd") + (all ? "展開全部版面" : "摺疊全部版面"); a.dataset.all = all ? "1" : "";
}
const MK = { page: "分頁符號", sec: "分節符號（下一頁）", cont: "分節符號（同頁接續）" };
const noteBtn = q => q.notes ? `<button class="nb${q.note ? " has" : ""}" data-note="${q.i}" title="${q.note ? "修改備註" : "加備註"}">${ic("note")}<span>${q.note ? esc(q.note) : "加備註"}</span></button>` : "";
function editNote(b) {
  const i = +b.dataset.note, was = S.scan.sections[i].note, x = document.createElement("input");
  x.className = "ni"; x.maxLength = 60; x.value = was; x.placeholder = "例如：第五章 A3 圖面"; x.setAttribute("aria-label", "版面備註");
  S.noting = true; b.replaceWith(x); x.focus();
  let done = false;
  const end = save => {
    if (done) return; done = true; S.noting = false; const t = x.value.trim();
    if (!save || t === was) return drawMap();
    go(async ctx => { await E.setNote(ctx, S.scan, i, t); await refresh(ctx); say(t ? "備註已加入。存檔後才會保留。" : "備註已刪除。"); }).then(() => { if (x.isConnected) drawMap(); });
  };
  x.onkeydown = e => { if (e.isComposing) return; if (e.key === "Enter") end(true); if (e.key === "Escape") end(false); };
  x.onblur = () => end(true);
}
function pick(n) {
  if (n !== S.sel) { S.sel = n; S.scope = "page"; }
  document.querySelectorAll(".pg").forEach(x => x.setAttribute("aria-pressed", +x.dataset.n === n)); markSec(); drawAct();
}
/* 在文件上點一下，面板跟著跳到那一頁 */
async function followCursor() {
  if (S.tab !== "pages" || !S.full || !S.follow || S.fold || S.ask || S.margin || S.noting || !S.scan || Date.now() < S.hold) return;
  await go(async ctx => {
    const n = await E.cursorPage(ctx); if (n > S.scan.total) await refresh(ctx);
    pick(n); let b = document.querySelector(`.pg[data-n="${n}"]`); if (!b) return;
    if (b.closest("[hidden]")) b = b.closest(".sec").querySelector(".sech");
    b.style.scrollMarginTop = $("#top").offsetHeight + 8 + "px"; b.style.scrollMarginBottom = $("#act").offsetHeight + 8 + "px";
    b.scrollIntoView({ block: "nearest" });
  }, true);
}
$("#follow").onchange = e => { S.follow = e.target.checked; followCursor(); };
const FOLDED = "章節收合時頁數會改變，請先按「全部展開」再使用這個功能。";
function drawAct() {
  const a = $("#act"), s = S.scan, p = s && s.pages[S.sel - 1];
  a.hidden = !p || S.tab !== "pages" || !!S.fold; if (a.hidden) return;
  const q = s.sections[p.secs[0]], n = q.end - q.start + 1;
  const solo = n === 1, ori = q.orientation === "Landscape";
  const who = solo || S.scope === "page" ? "第 " + p.n + " 頁" : span(q);
  if (S.ask) {
    a.innerHTML = `<h2>會一起改變 ${span(q)}</h2><p class="sub">這 ${n} 頁共用版面 ${letter(q.i)}。</p><div class="row"><button class="pri" data-a="yes">${ic("ok")}改這 ${n} 頁</button><button data-a="no">${ic("no")}取消</button></div>`;
    return;
  }
  a.innerHTML = `<h2>第 ${p.n} 頁</h2><div class="sub">${solo ? "這頁已獨立，改版面不會影響別頁。" : "和" + span(q) + "共用版面 " + letter(q.i) + "。"}</div>` +
    (solo ? "" : `<div class="seg"><button data-s="page" aria-pressed="${S.scope === "page"}">${ic("one")}只改這頁</button><button data-s="layout" aria-pressed="${S.scope === "layout"}">${ic("all")}整個版面（${n} 頁）</button></div>`) +
    (S.margin
      ? `<div class="m">${[["上", "top"], ["下", "bottom"], ["左", "left"], ["右", "right"]].map(([t, k]) => `<label class="f">${t}<input type="number" step="0.1" min="0" max="15" id="m-${k}" value="${cm(q[k])}"></label>`).join("")}</div><div class="sub">單位：公分</div><div class="row" style="margin-top:6px"><button class="pri" data-a="margin">${ic("ok")}套用到${who}</button><button data-a="mx">${ic("no")}取消</button></div>`
      : `<div class="row" style="margin-top:8px"><button data-a="ori">${ic(ori ? "port" : "land")}改成${ori ? "直式" : "橫式"}</button><button data-a="mo">${ic("margin")}改邊界</button>${solo ? "" : `<button data-a="iso">${ic("iso")}讓這頁獨立</button>`}${p.n < s.total && !s.sections.some(x => x.end === p.n) ? `<button data-a="pin" title="這頁增減文字時，下一頁仍從同一段開始">${ic("pin")}固定下一頁開頭</button>` : ""}</div>`);
}
async function refresh(ctx) { 
  const s = await E.scan(ctx);
  for (const f of [E.breaks, E.notes]) try { await f(ctx, s); } catch (e) { console.warn(e); }  // 標記或備註讀不到時，頁面清單照常顯示
  S.scan = s; S.sel = Math.min(S.sel, s.total); drawMap();
}

/* 執行動作並回報影響 */
async function act(done, fn, page) {
  if (S.fold) return say(FOLDED, true);
  return go(async ctx => {
    const before = await E.scan(ctx);
    const r = await fn(ctx, before);
    if (r && r.already) { S.scan = before; drawMap(); say("這裡原本就已經分開了，不需要更動。"); return; }
    await refresh(ctx);
    const c = E.compare(before, S.scan, page);
    const nb = S.scan.pages.filter(p => p.blank).length - before.pages.filter(p => p.blank).length;
    say(done + (r && r.note ? "\n" + r.note : "") + "\n" + c.text + (nb > 0 ? "\n多出 " + nb + " 個空白頁，可到「檢查」清除。" : "") + "\n不滿意可按 " + UNDO + " 復原（可能要按幾次）。", c.level === "warn" || nb > 0);
    if (S.base) S.base = S.scan;
  });
}
let pending = null;
function layout(v, done) {
  const q = S.scan.sections[S.scan.pages[S.sel - 1].secs[0]], n = S.sel;
  const scope = q.start === q.end ? "layout" : S.scope;
  const run = () => { S.margin = false; return act(done, ctx => E.setLayout(ctx, n, scope, v), n); };
  if (scope === "layout" && q.end > q.start) { pending = run; S.ask = true; drawAct(); } else run();
}
$("#map").onclick = e => {
  const tw = e.target.closest("[data-tw]");
  if (tw) { const k = S.scan.sections[+tw.dataset.tw].key; S.shut.has(k) ? S.shut.delete(k) : S.shut.add(k); return drawMap(); }
  const m = e.target.closest("[data-mt]"), nb = e.target.closest("[data-note]"), dr = e.target.closest("[data-drop]");
  if (m) return go(ctx => E.gotoBreak(ctx, S.scan, m.dataset.mt, +m.dataset.mk));
  if (nb) return editNote(nb);
  if (dr) return go(async ctx => { await E.dropNote(ctx, dr.dataset.drop); await refresh(ctx); });
  const b = e.target.closest(".pg"); if (!b) return;
  S.hold = Date.now() + 1500; S.sel = +b.dataset.n; S.ask = S.margin = false; S.scope = "page";
  document.querySelectorAll(".pg").forEach(x => x.setAttribute("aria-pressed", x === b)); markSec(); drawAct();
  go(async ctx => { (await E.pageObj(ctx, S.sel)).getRange("Start").select("Start"); await ctx.sync(); }, true);
};
$("#act").onclick = e => {
  const b = e.target.closest("button"); if (!b) return;
  if (b.dataset.s) { S.scope = b.dataset.s; return drawAct(); }
  const n = S.sel, q = S.scan.sections[S.scan.pages[n - 1].secs[0]];
  ({
    ori: () => { const to = q.orientation === "Landscape" ? "Portrait" : "Landscape"; layout({ orientation: to }, "已改成" + (to === "Landscape" ? "橫式。" : "直式。")); },
    mo: () => { S.margin = true; drawAct(); }, mx: () => { S.margin = false; drawAct(); },
    margin: () => {
      const v = {}; for (const k of ["top", "bottom", "left", "right"]) { const x = parseFloat($("#m-" + k).value); if (!(x >= 0 && x <= 15)) return say("邊界請填 0 到 15 公分。", true); if (Math.abs(x - cm(q[k])) > .004) v[k + "Margin"] = x * CM; }
      if (!Object.keys(v).length) { S.margin = false; drawAct(); return say("邊界沒有變更。"); }
      layout(v, "邊界已更新。");
    },
    iso: () => act("第 " + n + " 頁已獨立。", (ctx, s) => E.isolate(ctx, n, s), n),
    pin: () => act("已固定第 " + (n + 1) + " 頁的開頭。", ctx => E.pinNext(ctx, n), n),
    yes: () => { S.ask = false; const r = pending; pending = null; r && r(); }, no: () => { S.ask = false; pending = null; drawAct(); }
  })[b.dataset.a]();
};
$("#reload").onclick = () => { if (S.fold) return say(FOLDED, true); say(""); go(refresh); };
$("#cutHere").onclick = () => go(async ctx => { ctx.document.getSelection().paragraphs.getFirst().insertBreak("SectionNext", "Before"); await ctx.sync(); say("已從這段分出新版面。可按 " + UNDO + " 復原。"); });

/* ---------- 編輯提醒 ---------- */
function touched() { clearTimeout(S.timer); S.timer = setTimeout(checkImpact, 2500); }
async function checkImpact() {
  if (!S.base || S.fold) return; if (S.busy || S.noting) return touched();
  await go(async ctx => {
    const before = S.base; await refresh(ctx);
    const c = E.compare(before, S.scan); S.base = S.scan;
    if (c.level === "warn") say(c.text, true); else if (!c.same) say(c.text);
  }, true);
}
$("#watch").onchange = async e => {
  if (e.target.checked && S.fold) { e.target.checked = false; return say(FOLDED, true); }
  if (e.target.checked) await go(async ctx => {
    await refresh(ctx); S.base = S.scan;
    const d = ctx.document;
    S.handlers = [d.onParagraphChanged, d.onParagraphAdded, d.onParagraphDeleted].map(h => h.add(async () => touched()));
    await ctx.sync(); say("已開始留意。停止打字約 3 秒後，會說明哪些頁受到影響。" + (S.scan.total > 80 ? "\n這份文件較長，每次比對會花比較久。" : ""));
  });
  else {
    S.base = null; clearTimeout(S.timer); const hs = S.handlers; S.handlers = []; say("");
    try { if (hs.length) await Word.run(hs[0].context, async c => { hs.forEach(h => h.remove()); await c.sync(); }); } catch (x) { console.warn(x); }
  }
  if (e.target.checked && !S.base) e.target.checked = false;
};

/* ---------- 段落 ---------- */
const AL = { Left: "靠左", Centered: "置中", Right: "靠右", Justified: "左右對齊", Mixed: "不一致", Unknown: "不明" };
async function readPara() {
  if (S.tab !== "para") return;
  await go(async ctx => {
    const ps = ctx.document.getSelection().paragraphs;
    ps.load("items/text,items/style,items/alignment,items/firstLineIndent,items/leftIndent,items/rightIndent,items/spaceBefore,items/spaceAfter,items/lineSpacing,items/tableNestingLevel,items/isListItem,items/font/size");
    await ctx.sync(); drawPara(ps.items);
  }, true);
}
const r1 = v => Math.round(v * 10) / 10;
function explain(p, fs) {
  const r = [], ch = v => Math.round(v / fs * 10) / 10;
  r.push("文字" + (AL[p.alignment] || p.alignment) + "。");
  if (p.firstLineIndent > .5) r.push("第一行往內縮約 " + ch(p.firstLineIndent) + " 個字。");
  if (p.firstLineIndent < -.5) r.push("第一行凸出約 " + ch(-p.firstLineIndent) + " 個字，第二行起往內縮（常見於編號條列）。");
  if (p.leftIndent > .5) r.push("整段離左邊界 " + cm(p.leftIndent) + " 公分。");
  if (p.leftIndent < -.5) r.push("整段凸出左邊界 " + cm(-p.leftIndent) + " 公分。");
  if (p.rightIndent > .5) r.push("整段離右邊界 " + cm(p.rightIndent) + " 公分。");
  r.push(p.spaceBefore || p.spaceAfter ? "和上一段多隔 " + r1(p.spaceBefore) + " 點，和下一段多隔 " + r1(p.spaceAfter) + " 點。" : "和前後段落之間沒有額外間距。");
  r.push("行距約 " + Math.round(p.lineSpacing / 12 * 100) / 100 + " 倍。");
  if (p.isListItem) r.push("這段是編號或項目符號，縮排由清單控制。");
  if (p.tableNestingLevel) r.push("這段在表格裡，改間距會改變列高。");
  return r;
}
function drawPara(it) {
  if (!it.length) return; const p = it[0], fs = p.font.size || 12, many = it.length > 1;
  const f = (t, id, v, u, st) => `<label class="f"><span>${ic(id)}${t}</span><input type="number" step="${st}" id="p-${id}" value="${v}" data-o="${v}"><span class="sub">${u}</span></label>`;
  $("#para").innerHTML = `<h2>${many ? "選了 " + it.length + " 段" : "這一段"}</h2><div class="sub">${esc(p.text.trim().slice(0, 40) || "（空白段落）")}</div>
  <div class="card"><b>目前的樣子${many ? "（以第一段為準）" : ""}</b><ul>${explain(p, fs).map(x => "<li>" + x + "</li>").join("")}</ul><p class="sub" style="margin:8px 0 0">套用樣式：${esc(p.style || "多種")}</p></div>
  <div class="card"><b>調整</b><div class="seg">${["Left", "Centered", "Right", "Justified"].map(a => `<button data-al="${a}" aria-pressed="${a === p.alignment}">${ic(a)}${a === "Justified" ? "兩端" : AL[a]}</button>`).join("")}</div>
  ${f("第一行縮排", "first", Math.round(p.firstLineIndent / fs * 10) / 10, "字", .5)}${f("整段左縮", "left", cm(p.leftIndent), "公分", .1)}${f("整段右縮", "right", cm(p.rightIndent), "公分", .1)}${f("段前間距", "before", r1(p.spaceBefore), "點", 1)}${f("段後間距", "after", r1(p.spaceAfter), "點", 1)}${f("行距", "line", Math.round(p.lineSpacing / 12 * 100) / 100, "倍", .05)}
  <button class="pri" id="pApply">${ic("ok")}套用到${many ? "這 " + it.length + " 段" : "這一段"}</button><p class="sub" style="margin:8px 0 0">只改選取的段落，不會動到同樣式的其他段落。</p></div>`;
}
$("#para").onclick = e => {
  const al = e.target.closest("[data-al]"), ap = e.target.closest("#pApply");
  if (al) return $("#para").querySelectorAll("[data-al]").forEach(b => b.setAttribute("aria-pressed", b === al)), al.dataset.ch = "1";
  if (!ap) return;
  const v = {}; let bad = false;
  $("#para").querySelectorAll("input").forEach(i => { if (i.value === i.dataset.o) return; const x = parseFloat(i.value), k = i.id.slice(2); if (!isFinite(x) || (k === "line" && x <= 0) || (["before", "after"].includes(k) && x < 0)) bad = true; v[k] = x; });
  if (bad) return say("有欄位不是有效的數字，請檢查。", true);
  const ch = $("#para").querySelector('[data-al][aria-pressed=true][data-ch]');
  if (ch) v.al = ch.dataset.al;
  if (!Object.keys(v).length) return say("沒有變更任何設定。");
  const write = async ctx => {
    const ps = ctx.document.getSelection().paragraphs; ps.load("items/font/size"); await ctx.sync();
    ps.items.forEach(p => {
      if (v.al) p.alignment = v.al;
      if ("left" in v) p.leftIndent = v.left * CM; if ("right" in v) p.rightIndent = v.right * CM;
      if ("first" in v) p.firstLineIndent = v.first * (p.font.size || 12);
      if ("before" in v) p.spaceBefore = v.before; if ("after" in v) p.spaceAfter = v.after; if ("line" in v) p.lineSpacing = v.line * 12;
    });
    await ctx.sync();
  };
  (S.full && !S.fold ? act("段落已更新。", write) : go(async c => { await write(c); say("段落已更新。"); })).then(readPara);
};

/* ---------- 檢查 ---------- */
let found = [];
const INFO = {
  blank: i => ["第 " + i.page + " 頁是空白頁", "移除多餘的空段落，不會合併版面設定。", "清除"],
  enter: i => ["第 " + i.page + " 頁用 " + i.count + " 個 Enter 推到下一頁", "前面多一行字，後面就會跑掉。改成真正的換頁就不會。", "改成換頁"],
  table: i => ["表格從第 " + i.page + " 頁跨到第 " + i.to + " 頁", "下一頁看不到標題列。可讓第一列在每頁重複出現。", "重複標題列"],
  float: i => ["浮動圖片：" + (i.name || "未命名"), "圖片不跟著文字走，改字時容易亂跳。可固定在文字之間，但圖片位置會改變。", "固定在文字裡"]
};
function drawIssues() {
  $("#issues").innerHTML = found.length ? found.map((i, k) => { const [t, d, b] = INFO[i.type](i); return `<div class="card"><b>${ic(i.type)}${esc(t)}</b><p class="sub">${d}</p><div class="row"><button data-fix="${k}">${ic("ok")}${b}</button><button data-go="${k}">${ic("go")}帶我去看</button></div></div>`; }).join("") : `<div class="card">沒有發現會造成跑版的問題。</div>`;
}
const inspect = async ctx => { const r = await E.inspect(ctx); found = r.issues; await refresh(ctx); drawIssues(); };
$("#run").onclick = () => { if (S.fold) return say(FOLDED, true); say(""); go(inspect); };
$("#issues").onclick = e => {
  const b = e.target.closest("button"); if (!b) return;
  const f = b.dataset.fix, g = b.dataset.go;
  if (g) go(ctx => E.locate(ctx, found[g]));
  if (f) act("已處理。", ctx => E.fix(ctx, found[f])).then(() => go(inspect));
};

/* ---------- 樣式清單 ---------- */
async function readStyles() {
  if (S.tab !== "style" || !S.full) return;
  await go(async ctx => {
    const r = await E.pageStyles(ctx);
    if (S.mark !== null && S.sty && S.sty.page !== r.page) { await E.mark(ctx, r.page, null); S.mark = null; }
    S.sty = r; drawStyles();
  }, true);
}
function drawStyles() {
  const r = S.sty; if (!r) return;
  $("#styles").innerHTML = `<h2>第 ${r.page} 頁用了 ${r.list.length} 種樣式</h2><p class="sub">底色標出的是游標所在段落的樣式。點一下，可在文件上暫時標示這頁所有使用它的段落，再點一次取消。</p><div class="sty">` +
    r.list.map((s, i) => `<button data-i="${i}" class="${s.name === r.current ? "cur" : ""}" aria-pressed="${S.mark === s.name}"><span class="n">${esc(s.name || "（混合樣式）")}</span><span class="c">${s.count} 段</span><span class="d">${esc([s.font || "字型不一", s.size ? s.size + " 點" : "大小不一", s.table ? "表格內" : ""].filter(Boolean).join("・"))}</span><span class="d">${esc(s.sample || "（空白段落）")}</span></button>`).join("") + "</div>";
}
$("#styles").onclick = e => {
  const b = e.target.closest("[data-i]"); if (!b) return;
  const s = S.sty.list[+b.dataset.i], on = S.mark !== s.name;
  go(async ctx => { await E.mark(ctx, S.sty.page, on ? s.name : null); S.mark = on ? s.name : null; drawStyles(); });
};

/* ---------- 章節收合 ---------- */
$("#fold").onclick = e => {
  const b = e.target.closest("button"); if (!b) return; const m = b.dataset.f;
  go(async ctx => {
    await E.fold(ctx, m); S.fold = m === "open" ? "" : m;
    document.querySelectorAll("#fold button").forEach(x => x.setAttribute("aria-pressed", x.dataset.f === m && m !== "open"));
    $("#foldnote").hidden = !S.fold; $("#view").hidden = !!S.fold; $("#map").hidden = !!S.fold;
    if (S.fold) drawAct(); else { await refresh(ctx); if (S.base) S.base = S.scan; }
    say(m === "open" ? "已展開全部章節。" : m === "shut" ? "已收合全部章節，內容都還在。" : "只展開游標所在的章節，其他已收合，內容都還在。");
  }).then(readStyles);
};

/* ---------- 縮圖大小、全部摺疊 ---------- */
function setSize(k) {
  S.size = SZ[k] ? k : "m"; document.querySelectorAll("#size button").forEach(b => b.setAttribute("aria-pressed", b.dataset.z === S.size));
  try { localStorage.setItem("ph-size", S.size); } catch (e) { /* 無法記住時照常使用 */ }
  drawMap();
}
$("#size").onclick = e => { const b = e.target.closest("button"); if (b) setSize(b.dataset.z); };
$("#shutall").onclick = e => { if (!S.scan) return; const open = e.currentTarget.dataset.all; S.shut = new Set(open ? [] : S.scan.sections.map(q => q.key)); drawMap(); };

/* ---------- 字級 ---------- */
function setFs(n) {
  S.fs = Math.max(9, Math.min(16, n)); document.documentElement.style.setProperty("--fs", S.fs); $("#fsv").textContent = S.fs;
  try { localStorage.setItem("ph-fs", S.fs); } catch (e) { /* 無法記住字級時照常使用 */ }
}
$("#fs").onclick = e => { const b = e.target.closest("button"); if (b) setFs(S.fs + +b.dataset.d); };
let fs0 = 10; try { fs0 = +localStorage.getItem("ph-fs") || 10; } catch (e) { /* 同上 */ }
setFs(fs0);
let sz0 = "m"; try { sz0 = localStorage.getItem("ph-size") || "m"; } catch (e) { /* 同上 */ }
setSize(sz0);
let rz; window.addEventListener("resize", () => { clearTimeout(rz); rz = setTimeout(() => { if (S.size === "x" && !S.noting) drawMap(); }, 200); }); $("#ver").textContent = "版本 " + VER;
document.querySelectorAll("[data-ic]").forEach(x => x.insertAdjacentHTML("afterbegin", ic(x.dataset.ic)));

/* ---------- 啟動 ---------- */
document.querySelector("nav").onclick = e => {
  const nb = e.target.closest("[data-t]"); if (!nb) return; const t = nb.dataset.t;
  if (S.tab === "style" && t !== "style" && S.mark !== null) { S.mark = null; go(ctx => E.mark(ctx, 1, null), true); }
  S.tab = t; say(""); window.scrollTo(0, 0);
  document.querySelectorAll("nav button").forEach(b => b.setAttribute("aria-selected", b.dataset.t === t));
  ["pages", "para", "style", "check"].forEach(k => $("#t-" + k).hidden = k !== t); drawAct(); if (t === "para") readPara(); if (t === "style") readStyles();
};
Office.onReady(info => {
  if (info.host !== "Word") return say("請從 Word 裡開啟這個面板。", true);
  const sup = E.support(); S.full = sup.pages; $("#fold").hidden = !sup.fold; $("#full").hidden = !S.full; $("#old").hidden = S.full;
  if (!S.full) { $("#run").disabled = true; $("#styles").innerHTML = "<p class=sub>這台 Word 的版本不支援樣式清單。</p>"; $("#issues").innerHTML = '<div class="card">這台 Word 的版本不支援檢查功能。</div>'; }
  let t; Office.context.document.addHandlerAsync(Office.EventType.DocumentSelectionChanged, () => { clearTimeout(t); t = setTimeout(() => { readPara(); readStyles(); followCursor(); }, 400); });
  if (S.full) go(refresh);
});
