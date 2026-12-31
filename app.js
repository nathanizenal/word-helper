/* Word 頁面助手：畫面 */
const $ = s => document.querySelector(s), E = Engine;
const COL = ["#2f7fb5", "#c4632d", "#4c8a4a", "#8a5aa8", "#b08a12", "#b0436a", "#3d8c8c", "#6b6f73"];
const CM = 28.3465, cm = pt => Math.round(pt / CM * 100) / 100;
const UNDO = /Mac/.test(navigator.platform) ? "Cmd+Z" : "Ctrl+Z";
const S = { full: false, scan: null, base: null, sel: 0, scope: "page", tab: "pages", busy: false, ask: false, margin: false, handlers: [], timer: 0 };
const esc = t => String(t).replace(/[&<>"]/g, c => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" }[c]));
const letter = i => (i >= 26 ? String.fromCharCode(64 + Math.floor(i / 26)) : "") + String.fromCharCode(65 + i % 26);
const span = s => s.start === s.end ? "第 " + s.start + " 頁" : "第 " + s.start + "–" + s.end + " 頁";

function say(t, warn) { const m = $("#msg"); m.hidden = !t; m.textContent = t || ""; m.className = warn ? "warn" : ""; }

async function go(fn, quiet) {
  if (S.busy) return;
  S.busy = true; document.body.classList.add("busy");
  try { return await Word.run(fn); }
  catch (e) {
    if (e instanceof E.Stop) say(e.message, true);
    else if (!quiet) { console.error(e); say("Word 沒有完成這個動作，文件可能只改了一部分，請按 " + UNDO + " 復原。\n（" + (e.code || "") + " " + (e.message || e) + "）", true); }
  } finally { S.busy = false; document.body.classList.remove("busy"); }
}

/* ---------- 頁面 ---------- */
function drawMap() {
  const s = S.scan; if (!s) return;
  $("#map").innerHTML = s.sections.map(q => {
    const mine = s.pages.filter(p => p.secs[0] === q.i);
    return `<div class="sec" style="--c:${COL[q.i % COL.length]}"><div class="sech"><b>版面 ${letter(q.i)}</b><span class="sub">${span(q)}・${q.orientation === "Landscape" ? "橫式" : "直式"}${q.cont ? "・與前一版面同頁" : ""}</span></div><div class="pages">` +
      mine.map(p => {
        const k = 58 / Math.max(p.w, p.h) * 1.1, t = p.text.replace(/\s+/g, " ").trim().slice(0, 60);
        return `<button class="pg${p.blank ? " blank" : ""}" data-n="${p.n}" aria-pressed="${p.n === S.sel}" aria-label="第 ${p.n} 頁"><span class="sheet" style="width:${p.w * k | 0}px;height:${p.h * k | 0}px">${p.blank ? "空白頁" : esc(t)}</span>${p.n}</button>`;
      }).join("") + "</div></div>";
  }).join("");
  drawAct();
}
function drawAct() {
  const a = $("#act"), s = S.scan, p = s && s.pages[S.sel - 1];
  a.hidden = !p || S.tab !== "pages"; if (a.hidden) return;
  const q = s.sections[p.secs[0]], n = q.end - q.start + 1;
  const solo = n === 1, ori = q.orientation === "Landscape";
  const who = solo || S.scope === "page" ? "第 " + p.n + " 頁" : span(q);
  if (S.ask) {
    a.innerHTML = `<h2>會一起改變 ${span(q)}</h2><p class="sub">這 ${n} 頁共用版面 ${letter(q.i)}。</p><div class="row"><button class="pri" data-a="yes">改這 ${n} 頁</button><button data-a="no">取消</button></div>`;
    return;
  }
  a.innerHTML = `<h2>第 ${p.n} 頁</h2><div class="sub">${solo ? "這頁已獨立，改版面不會影響別頁。" : "和" + span(q) + "共用版面 " + letter(q.i) + "。"}</div>` +
    (solo ? "" : `<div class="seg"><button data-s="page" aria-pressed="${S.scope === "page"}">只改這頁</button><button data-s="layout" aria-pressed="${S.scope === "layout"}">改整個版面（${n} 頁）</button></div>`) +
    (S.margin
      ? `<div class="m">${[["上", "top"], ["下", "bottom"], ["左", "left"], ["右", "right"]].map(([t, k]) => `<label class="f">${t}<input type="number" step="0.1" min="0" max="15" id="m-${k}" value="${cm(q[k])}"></label>`).join("")}</div><div class="sub">單位：公分</div><div class="row" style="margin-top:6px"><button class="pri" data-a="margin">套用到${who}</button><button data-a="mx">取消</button></div>`
      : `<div class="row" style="margin-top:8px"><button data-a="ori">改成${ori ? "直式" : "橫式"}</button><button data-a="mo">改邊界</button>${solo ? "" : `<button data-a="iso">讓這頁獨立</button>`}${p.n < s.total ? `<button data-a="pin" title="這頁增減文字時，下一頁仍從同一段開始">固定下一頁開頭</button>` : ""}</div>`);
}
async function refresh(ctx) { S.scan = await E.scan(ctx); S.sel = Math.min(S.sel, S.scan.total); drawMap(); }

/* 執行動作並回報影響 */
async function act(done, fn, page) {
  return go(async ctx => {
    const before = await E.scan(ctx);
    const r = await fn(ctx, before);
    if (r && r.already) { S.scan = before; drawMap(); say("這裡原本就已經分開了，不需要更動。"); return; }
    await refresh(ctx);
    const c = E.compare(before, S.scan, page);
    const nb = S.scan.pages.filter(p => p.blank).length - before.pages.filter(p => p.blank).length;
    say(done + "\n" + c.text + (nb > 0 ? "\n多出 " + nb + " 個空白頁，可到「檢查」清除。" : "") + "\n不滿意可按 " + UNDO + " 復原（可能要按幾次）。", c.level === "warn" || nb > 0);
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
  const b = e.target.closest(".pg"); if (!b) return;
  S.sel = +b.dataset.n; S.ask = S.margin = false; S.scope = "page";
  document.querySelectorAll(".pg").forEach(x => x.setAttribute("aria-pressed", x === b)); drawAct();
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
$("#reload").onclick = () => { say(""); go(refresh); };
$("#cutHere").onclick = () => go(async ctx => { ctx.document.getSelection().paragraphs.getFirst().insertBreak("SectionNext", "Before"); await ctx.sync(); say("已從這段分出新版面。可按 " + UNDO + " 復原。"); });

/* ---------- 編輯提醒 ---------- */
function touched() { clearTimeout(S.timer); S.timer = setTimeout(checkImpact, 2500); }
async function checkImpact() {
  if (!S.base) return; if (S.busy) return touched();
  await go(async ctx => {
    const before = S.base; await refresh(ctx);
    const c = E.compare(before, S.scan); S.base = S.scan;
    if (c.level === "warn") say(c.text, true); else say(c.text);
  }, true);
}
$("#watch").onchange = async e => {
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
function explain(p, fs) {
  const r = [], ch = v => Math.round(v / fs * 10) / 10;
  r.push("文字" + (AL[p.alignment] || p.alignment) + "。");
  if (p.firstLineIndent > .5) r.push("第一行往內縮約 " + ch(p.firstLineIndent) + " 個字。");
  if (p.firstLineIndent < -.5) r.push("第一行凸出約 " + ch(-p.firstLineIndent) + " 個字，第二行起往內縮（常見於編號條列）。");
  if (p.leftIndent > .5) r.push("整段離左邊界 " + cm(p.leftIndent) + " 公分。");
  if (p.rightIndent > .5) r.push("整段離右邊界 " + cm(p.rightIndent) + " 公分。");
  r.push(p.spaceBefore || p.spaceAfter ? "和上一段多隔 " + p.spaceBefore + " 點，和下一段多隔 " + p.spaceAfter + " 點。" : "和前後段落之間沒有額外間距。");
  r.push("行距約 " + Math.round(p.lineSpacing / 12 * 100) / 100 + " 倍。");
  if (p.isListItem) r.push("這段是編號或項目符號，縮排由清單控制。");
  if (p.tableNestingLevel) r.push("這段在表格裡，改間距會改變列高。");
  return r;
}
function drawPara(it) {
  if (!it.length) return; const p = it[0], fs = p.font.size || 12, many = it.length > 1;
  const f = (t, id, v, u, st) => `<label class="f">${t}<input type="number" step="${st}" id="p-${id}" value="${v}" data-o="${v}"><span class="sub">${u}</span></label>`;
  $("#para").innerHTML = `<h2>${many ? "選了 " + it.length + " 段" : "這一段"}</h2><div class="sub">${esc(p.text.trim().slice(0, 40) || "（空白段落）")}</div>
  <div class="card"><b>目前的樣子${many ? "（以第一段為準）" : ""}</b><ul>${explain(p, fs).map(x => "<li>" + x + "</li>").join("")}</ul><p class="sub" style="margin:8px 0 0">套用樣式：${esc(p.style || "多種")}</p></div>
  <div class="card"><b>調整</b><div class="seg">${["Left", "Centered", "Right", "Justified"].map(a => `<button data-al="${a}" aria-pressed="${a === p.alignment}">${a === "Justified" ? "兩端" : AL[a]}</button>`).join("")}</div>
  ${f("第一行縮排", "first", Math.round(p.firstLineIndent / fs * 10) / 10, "字", .5)}${f("整段左縮", "left", cm(p.leftIndent), "公分", .1)}${f("整段右縮", "right", cm(p.rightIndent), "公分", .1)}${f("與上一段間距", "before", p.spaceBefore, "點", 1)}${f("與下一段間距", "after", p.spaceAfter, "點", 1)}${f("行距", "line", Math.round(p.lineSpacing / 12 * 100) / 100, "倍", .05)}
  <button class="pri" id="pApply">套用到${many ? "這 " + it.length + " 段" : "這一段"}</button><p class="sub" style="margin:8px 0 0">只改選取的段落，不會動到同樣式的其他段落。</p></div>`;
}
$("#para").onclick = e => {
  const al = e.target.closest("[data-al]");
  if (al) return $("#para").querySelectorAll("[data-al]").forEach(b => b.setAttribute("aria-pressed", b === al)), al.dataset.ch = "1";
  if (e.target.id !== "pApply") return;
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
  (S.full ? act("段落已更新。", write) : go(async c => { await write(c); say("段落已更新。"); })).then(readPara);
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
  $("#issues").innerHTML = found.length ? found.map((i, k) => { const [t, d, b] = INFO[i.type](i); return `<div class="card"><b>${esc(t)}</b><p class="sub">${d}</p><div class="row"><button data-fix="${k}">${b}</button><button data-go="${k}">帶我去看</button></div></div>`; }).join("") : `<div class="card">沒有發現會造成跑版的問題。</div>`;
}
const inspect = async ctx => { const r = await E.inspect(ctx); found = r.issues; S.scan = r.scan; drawMap(); drawIssues(); };
$("#run").onclick = () => { say(""); go(inspect); };
$("#issues").onclick = e => {
  const f = e.target.dataset.fix, g = e.target.dataset.go;
  if (g) go(ctx => E.locate(ctx, found[g]));
  if (f) act("已處理。", ctx => E.fix(ctx, found[f])).then(() => go(inspect));
};

/* ---------- 啟動 ---------- */
document.querySelector("nav").onclick = e => {
  const t = e.target.dataset.t; if (!t) return; S.tab = t; say("");
  document.querySelectorAll("nav button").forEach(b => b.setAttribute("aria-selected", b.dataset.t === t));
  ["pages", "para", "check"].forEach(k => $("#t-" + k).hidden = k !== t); drawAct(); if (t === "para") readPara();
};
Office.onReady(info => {
  if (info.host !== "Word") return say("請從 Word 裡開啟這個面板。", true);
  S.full = E.support().pages; $("#full").hidden = !S.full; $("#old").hidden = S.full;
  if (!S.full) { $("#run").disabled = true; $("#issues").innerHTML = '<div class="card">這台 Word 的版本不支援檢查功能。</div>'; }
  let t; Office.context.document.addHandlerAsync(Office.EventType.DocumentSelectionChanged, () => { clearTimeout(t); t = setTimeout(readPara, 400); });
  if (S.full) go(refresh);
});
