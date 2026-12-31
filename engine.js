/* Word 頁面助手：核心邏輯（不碰畫面） */
(function (root) {
  const SEC = "SectionNext";
  const clean = t => (t || "").replace(/[\s\u0000-\u001f\u00a0\u3000]/g, "");
  const isBlank = t => clean(t) === "";
  class Stop extends Error {}

  function support() {
    const ok = v => Office.context.requirements.isSetSupported("WordApiDesktop", v);
    return { pages: ok("1.2") && ok("1.3"), fold: ok("1.4") };
  }

  /* 讀出每一頁、每一節的狀態 */
  async function scan(ctx) {
    const pages = ctx.document.activeWindow.activePane.pages;
    pages.load("items/index,items/width,items/height");
    const secs = ctx.document.sections;
    secs.load("items");
    await ctx.sync();
    const pr = pages.items.map(p => { const r = p.getRange(); r.load("text"); return r; });
    const st = secs.items.map(s => { const p = s.body.getRange("Start").pages.getFirst(); p.load("index"); return p; });
    secs.items.forEach(s => s.pageSetup.load("orientation,pageWidth,pageHeight,topMargin,bottomMargin,leftMargin,rightMargin,sectionStart"));
    await ctx.sync();
    const total = pages.items.length;
    const sections = secs.items.map((s, i) => {
      const u = s.pageSetup;
      return { i, start: st[i].index, cont: i > 0 && u.sectionStart === "Continuous", orientation: u.orientation,
        w: u.pageWidth, h: u.pageHeight, top: u.topMargin, bottom: u.bottomMargin, left: u.leftMargin, right: u.rightMargin };
    });
    sections.forEach((s, i) => {
      const n = sections[i + 1];
      s.end = Math.max(s.start, !n ? total : n.cont ? n.start : n.start - 1);
    });
    const out = pages.items.map((p, k) => ({
      n: k + 1, w: p.width, h: p.height, text: pr[k].text || "",
      secs: sections.filter(s => s.start <= k + 1 && s.end >= k + 1).map(s => s.i), blank: false
    }));
    const cand = out.filter(p => isBlank(p.text)).map(p => {
      const r = pr[p.n - 1];
      r.inlinePictures.load("items"); r.shapes.load("items"); r.tables.load("items");
      return [p, r];
    });
    if (cand.length) {
      await ctx.sync();
      cand.forEach(([p, r]) => { p.blank = !r.inlinePictures.items.length && !r.shapes.items.length && !r.tables.items.length; });
    }
    return { total, pages: out, sections };
  }

  async function pageObj(ctx, n) {
    const c = ctx.document.activeWindow.activePane.pages;
    c.load("items"); await ctx.sync();
    if (!c.items[n - 1]) throw new Stop("找不到第 " + n + " 頁，請先按「重新讀取」。");
    return c.items[n - 1];
  }

  /* 第 n 頁的開頭段落。跨頁的段落算在它結束的那一頁，這樣永遠不會把一段切成兩半。 */
  async function anchor(ctx, n) {
    const p = (await pageObj(ctx, n)).getRange().paragraphs.getFirst();
    p.load("text,tableNestingLevel,uniqueLocalId");
    const sp = p.getRange("Start").pages.getFirst(); sp.load("index");
    await ctx.sync();
    if (p.tableNestingLevel > 1) throw new Stop("第 " + n + " 頁開頭是巢狀表格，無法安全切開。");
    if (p.tableNestingLevel === 1) {
      const t = p.parentTable;
      const tp = t.getRange("Start").pages.getFirst(); tp.load("index");
      const prev = t.getParagraphBeforeOrNullObject(); prev.load("text");
      await ctx.sync();
      if (tp.index < n) throw new Stop("有一個表格從第 " + tp.index + " 頁跨到第 " + n + " 頁，從中間切開會弄壞表格。請先讓表格完整落在同一頁，或把它拆成兩個表格。");
      if (prev.isNullObject) throw new Stop("這個表格前面沒有段落，無法插入分隔。請在表格前按一次 Enter 再試。");
      return { id: p.uniqueLocalId, moved: false, put: kind => prev.insertBreak(kind, "After") };
    }
    return { id: p.uniqueLocalId, moved: sp.index < n, put: kind => p.insertBreak(kind, "Before") };
  }

  function soloSection(s, n) {
    const pg = s.pages[n - 1];
    if (!pg) throw new Stop("請先選一頁。");
    if (pg.secs.length !== 1) throw new Stop("這一頁裡有「連續分節」（同一頁混用多種版面，例如分欄），自動處理容易弄亂，請手動調整。");
    return s.sections[pg.secs[0]];
  }

  /* 讓第 n 頁自成一節，回傳新的節序號 */
  async function isolate(ctx, n, s) {
    s = s || await scan(ctx);
    const sec = soloSection(s, n);
    const needStart = sec.start < n, needEnd = sec.end > n;
    if (!needStart && !needEnd) return { sec: sec.i, already: true };
    if (needEnd) soloSection(s, n + 1);
    const a = needStart ? await anchor(ctx, n) : null;
    const b = needEnd ? await anchor(ctx, n + 1) : null;
    if (b && b.moved) {
      const f = (await pageObj(ctx, n)).getRange().paragraphs.getFirst(); f.load("uniqueLocalId"); await ctx.sync();
      if (f.uniqueLocalId === b.id) throw new Stop("第 " + n + " 頁整頁都是同一個跨頁段落，切開會把句子斷成兩段。請先在想分開的地方按 Enter。");
    }
    if (b) b.put(SEC);
    if (a) a.put(SEC);
    await ctx.sync();
    // 分節符號本身佔一行，前一頁剛好滿版時會擠出空白頁，順手收掉
    const old = s.pages.filter(p => p.blank).length;
    for (let k = 0; k < 2; k++) {
      const t = await scan(ctx), bl = t.pages.filter(p => p.blank);
      const hit = bl.length > old && bl.reverse().find(p => p.n >= n && p.n <= n + 3);
      if (!hit) break;
      try { await removeBlank(ctx, hit.n); } catch (e) { if (e instanceof Stop) break; throw e; }
    }
    return { sec: sec.i + (needStart ? 1 : 0), already: false };
  }

  /* 改版面。scope: page = 只改這頁；layout = 整個版面 */
  async function setLayout(ctx, n, scope, v) {
    const s = await scan(ctx);
    const idx = scope === "page" ? (await isolate(ctx, n, s)).sec : soloSection(s, n).i;
    const secs = ctx.document.sections; secs.load("items"); await ctx.sync();
    const u = secs.items[idx].pageSetup;
    if (v.orientation) { u.orientation = v.orientation; await ctx.sync(); }
    ["topMargin", "bottomMargin", "leftMargin", "rightMargin"].forEach(k => { if (v[k] != null) u[k] = v[k]; });
    await ctx.sync();
  }

  /* 固定下一頁的開頭：這頁再怎麼增刪，下一頁都從同一段開始 */
  async function pinNext(ctx, n) {
    const s = await scan(ctx);
    if (n >= s.total) throw new Stop("這是最後一頁，後面沒有頁面需要固定。");
    const last = s.sections[Math.max(...s.pages[n - 1].secs)];
    if (last.end === n || /\f\s*$/.test(s.pages[n - 1].text)) return { already: true };
    (await anchor(ctx, n + 1)).put("Page");
    await ctx.sync();
    // 分頁符號自己佔一行；這頁剛好全滿時會擠出空白頁，改用不佔行的分節符號
    const t = await scan(ctx);
    const spill = t.pages.filter(p => p.blank).length > s.pages.filter(p => p.blank).length && t.pages[n] && t.pages[n].blank;
    if (!spill) return { already: false };
    await removeBlank(ctx, n + 1);
    (await anchor(ctx, n + 1)).put(SEC);
    await ctx.sync();
    return { already: false, note: "這頁已經全滿，所以改用分節來固定，前後會成為兩個版面，設定相同。" };
  }

  async function removeBlank(ctx, n) {
    const s = await scan(ctx);
    const pg = s.pages[n - 1];
    if (!pg || !pg.blank) throw new Stop("第 " + n + " 頁已經不是空白頁，請重新檢查。");
    const sec = soloSection(s, n);
    const keepLast = sec.end === n;             // 節的最後一段帶著版面設定，刪掉會弄亂前一節
    const ps = (await pageObj(ctx, n)).getRange().paragraphs;
    ps.load("items/text,items/tableNestingLevel"); await ctx.sync();
    if (ps.items.some(p => !isBlank(p.text) || p.tableNestingLevel > 0))
      throw new Stop("這個空白頁連著前一頁的文字，自動刪除可能刪到內容。請把游標放在空白頁最上方，按 Backspace。");
    const items = ps.items.slice(), last = items[items.length - 1];
    if (!last) throw new Stop("第 " + n + " 頁沒有可清除的段落。");
    const docEnd = n === s.total;
    const prev = items[0].getPreviousOrNullObject(); prev.load("tableNestingLevel"); await ctx.sync();
    if (keepLast && !docEnd) items.pop();
    // 文件結尾若緊接在表格後面，Word 規定要留一個段落，不能刪
    if (docEnd && (prev.isNullObject || prev.tableNestingLevel > 0)) items.pop();
    items.reverse().forEach(p => p.delete());
    await ctx.sync();
    const gone = async () => { const t = await scan(ctx); return t.pages.filter(p => p.blank).length < s.pages.filter(p => p.blank).length; };
    if (await gone()) return;
    // 前一段若以手動分頁符號結尾，空白頁就是它推出來的
    try {
      const f = (await pageObj(ctx, n)).getRange().paragraphs.getFirst().getPreviousOrNullObject(); f.load("text"); await ctx.sync();
      if (!f.isNullObject) {
        const m = f.search("^m"); m.load("items"); await ctx.sync();
        if (m.items.length) { m.items[m.items.length - 1].delete(); await ctx.sync(); if (await gone()) return; }
      }
    } catch (e) { if (e instanceof Stop) throw e; /* 此版 Word 不支援搜尋分頁符號，改用下一個方法 */ }
    // 刪不掉的那一段縮到最小，並收掉前一段的段後間距
    const rest = (await pageObj(ctx, n)).getRange().paragraphs;
    rest.load("items/text,items/tableNestingLevel"); await ctx.sync();
    if (rest.items.length && rest.items.every(p => isBlank(p.text) && !p.tableNestingLevel)) {
      const q = rest.items[rest.items.length - 1];
      q.font.size = 1; q.spaceBefore = 0; q.spaceAfter = 0; q.lineSpacing = 1;
      const z = q.getPreviousOrNullObject(); z.load("tableNestingLevel"); await ctx.sync();
      if (!z.isNullObject && !z.tableNestingLevel) z.spaceAfter = 0;
      await ctx.sync();
      if (await gone()) return;
    }
    throw new Stop("第 " + n + " 頁還是空白頁。可能是前一頁全滿，或前面有手動分頁符號。請把游標放在空白頁最上方按 Backspace，或把前一頁刪掉一行字。");
  }

  /* 找出會造成亂跳的原因 */
  async function inspect(ctx) {
    const s = await scan(ctx), out = [];
    s.pages.filter(p => p.blank).forEach(p => out.push({ type: "blank", page: p.n }));
    const body = ctx.document.body;
    const ps = body.paragraphs; ps.load("items/text,items/tableNestingLevel");
    const tb = body.tables; tb.load("items/rowCount,items/headerRowCount");
    const sh = body.shapes; sh.load("items/id,items/name,items/type,items/textWrap/type");
    await ctx.sync();
    const at = r => { const p = r.pages.getFirst(); p.load("index"); return p; };
    // 連按 Enter 換頁
    const runs = []; let a = -1;
    ps.items.forEach((p, i) => {
      const e = isBlank(p.text) && p.tableNestingLevel === 0;
      if (e && a < 0) a = i;
      if (!e && a >= 0) { if (a > 0 && i - a >= 3) runs.push([a, i]); a = -1; }
    });
    const rp = runs.map(([x, y]) => {
      const seg = ps.items.slice(x, y);
      seg.forEach(p => { p.inlinePictures.load("items"); p.shapes.load("items"); });
      return [at(ps.items[x - 1].getRange("End")), at(ps.items[y].getRange("Start")), seg];
    });
    const tp = tb.items.map(t => [at(t.getRange("Start")), at(t.getRange("End"))]);
    await ctx.sync();
    runs.forEach(([x, y], k) => {
      const [f, t, seg] = rp[k];
      if (t.index <= f.index) return;
      if (seg.some(p => p.inlinePictures.items.length || p.shapes.items.length)) return;
      if (s.sections.some(q => q.i > 0 && q.start >= f.index && q.start <= t.index)) return;
      if (ps.items[y].tableNestingLevel > 0) return;
      out.push({ type: "enter", page: f.index, from: x, to: y, count: y - x });
    });
    tb.items.forEach((t, i) => {
      if (tp[i][1].index > tp[i][0].index && !t.headerRowCount && t.rowCount > 1)
        out.push({ type: "table", page: tp[i][0].index, to: tp[i][1].index, index: i });
    });
    sh.items.forEach(q => {
      if (q.type === "Picture" && q.textWrap.type !== "Inline") out.push({ type: "float", id: q.id, name: q.name });
    });
    return { scan: s, issues: out };
  }

  async function fix(ctx, it) {
    if (it.type === "blank") return removeBlank(ctx, it.page);
    const body = ctx.document.body;
    if (it.type === "enter") {
      const ps = body.paragraphs; ps.load("items/text"); await ctx.sync();
      const seg = ps.items.slice(it.from, it.to);
      if (seg.length !== it.count || seg.some(p => !isBlank(p.text)) || !ps.items[it.to] || isBlank(ps.items[it.to].text))
        throw new Stop("文件在檢查後改過了，請重新檢查一次。");
      ps.items[it.to].insertBreak("Page", "Before");
      seg.reverse().forEach(p => p.delete());
      return ctx.sync();
    }
    if (it.type === "table") {
      const t = body.tables; t.load("items/headerRowCount"); await ctx.sync();
      if (!t.items[it.index]) throw new Stop("文件在檢查後改過了，請重新檢查一次。");
      t.items[it.index].headerRowCount = 1;
      return ctx.sync();
    }
    const q = await shapeById(ctx, it.id);
    q.textWrap.type = "Inline";
    return ctx.sync();
  }
  async function shapeById(ctx, id) {
    const c = ctx.document.body.shapes; c.load("items/id"); await ctx.sync();
    const q = c.items.find(x => x.id === id);
    if (!q) throw new Stop("找不到這張圖，請重新檢查一次。");
    return q;
  }
  async function locate(ctx, it) {
    if (it.type === "float") (await shapeById(ctx, it.id)).select();
    else (await pageObj(ctx, it.page)).getRange("Start").select("Start");
    await ctx.sync();
  }

  /* 比對前後兩次掃描，用白話說明影響 */
  function compare(b, a, edited) {
    const sig = p => clean(p.text), B = b.pages.map(sig), A = a.pages.map(sig), d = A.length - B.length;
    let head = 0; while (head < B.length && head < A.length && B[head] === A[head] && b.pages[head].w === a.pages[head].w) head++;
    let tail = 0; while (tail < B.length - head && tail < A.length - head && B[B.length - 1 - tail] === A[A.length - 1 - tail]) tail++;
    const from = head + 1, to = A.length - tail;
    const res = { delta: d, from, to, level: "ok", text: "" };
    if (head === B.length && !d) { res.same = true; res.text = "每一頁的內容都沒有移動。"; return res; }
    const span = to < from ? "" : from === to ? "第 " + from + " 頁" : "第 " + from + "–" + to + " 頁";
    const rest = tail ? (d ? "後面的內容沒變，只是頁碼" + (d > 0 ? "往後 " + d : "往前 " + -d) + " 頁。" : "其他頁都沒有動。") : "";
    const others = to - from + 1 - (edited >= from && edited <= to ? 1 : 0);
    if (!span) { res.level = d ? "warn" : "ok"; res.text = d ? "少了 " + -d + " 頁。" + rest : "其他頁都沒有動。"; return res; }
    if (!d && (edited ? others <= 0 : from === to)) { res.text = "只有" + span + "改變，其他頁都沒有動。"; return res; }
    res.level = "warn";
    res.text = span + "的內容有變動" + (d > 0 ? "，多出 " + d + " 頁" : d < 0 ? "，少了 " + -d + " 頁" : "") + "。" + rest;
    return res;
  }

  /* 收合標題。mode: open 全部展開｜shut 全部收合｜here 只留游標所在章節 */
  async function fold(ctx, mode) {
    const view = ctx.document.activeWindow.view;
    if (mode === "open") { view.expandAllHeadings(); return ctx.sync(); }
    const ps = ctx.document.body.paragraphs; ps.load("items/outlineLevel,items/text");
    const sel = ctx.document.getSelection(); sel.track();
    const cur = sel.paragraphs.getFirst(); cur.load("outlineLevel,tableNestingLevel");
    const next = cur.getNextOrNullObject(); next.load("outlineLevel"); next.track();
    await ctx.sync();
    const head = p => p.outlineLevel >= 1 && p.outlineLevel <= 9;
    if (!ps.items.some(p => head(p) && !isBlank(p.text)))
      throw new Stop("這份文件沒有使用「標題」樣式，Word 不知道章節從哪裡開始，所以無法收合。請先把章節名稱套用「標題 1」「標題 2」等樣式。");
    view.collapseAllHeadings(); await ctx.sync();
    if (mode === "shut") { ctx.document.getSelection().select("Start"); await ctx.sync(); }  // 捲回看得到標題的位置
    if (mode === "here") {
      // 選取被收合的內文時，Word 會自動展開它所在的章節
      if (head(cur) && !next.isNullObject && !head(next)) { next.select("Start"); await ctx.sync(); }
      sel.select(); await ctx.sync();
    }
    sel.untrack(); next.untrack(); await ctx.sync();
  }

  /* 游標所在頁面用到的段落樣式 */
  async function pageStyles(ctx) {
    const sel = ctx.document.getSelection();
    const cur = sel.paragraphs.getFirst(); cur.load("style");
    const pg = sel.pages.getFirst(); pg.load("index");
    const ps = pg.getRange().paragraphs;
    ps.load("items/style,items/text,items/tableNestingLevel,items/font/name,items/font/size");
    await ctx.sync();
    const map = new Map();
    ps.items.forEach(p => {
      const k = p.style || "";
      if (!map.has(k)) map.set(k, { name: k, count: 0, sample: "", font: p.font.name, size: p.font.size, table: true });
      const q = map.get(k); q.count++;
      if (!q.sample && !isBlank(p.text)) q.sample = p.text.trim().slice(0, 24);
      if (p.font.name !== q.font) q.font = ""; if (p.font.size !== q.size) q.size = 0;
      if (!p.tableNestingLevel) q.table = false;
    });
    return { page: pg.index, current: cur.style || "", list: [...map.values()] };
  }
  /* 在文件上暫時標示某樣式（不寫入文件）；name 為 null 時只清除 */
  async function mark(ctx, page, name) {
    ctx.document.body.getRange().removeHighlight(); await ctx.sync();
    if (name === null) return;
    const ps = (await pageObj(ctx, page)).getRange().paragraphs; ps.load("items/style"); await ctx.sync();
    ps.items.filter(p => (p.style || "") === name).forEach(p => p.getRange("Content").highlight());
    await ctx.sync();
  }

  /* ---- 分頁／分節符號位置 ---- */
  async function breaks(ctx, s) {
    const f = ctx.document.body.search("^m"); f.load("items"); await ctx.sync();
    const at = f.items.map(r => { const p = r.pages.getFirst(); p.load("index"); return p; });
    await ctx.sync();
    s.breakCount = f.items.length;
    s.pages.forEach(p => { p.marks = []; });
    at.forEach((p, k) => { const g = s.pages[p.index - 1]; if (g) g.marks.push({ t: "page", k }); });
    s.sections.slice(0, -1).forEach((q, i) => s.pages[q.end - 1].marks.push({ t: s.sections[i + 1].cont ? "cont" : "sec", k: i }));
  }
  async function gotoBreak(ctx, s, t, k) {
    const old = new Stop("文件改過了，請先按「重新讀取」。");
    if (t === "page") {
      const f = ctx.document.body.search("^m"); f.load("items"); await ctx.sync();
      if (f.items.length !== s.breakCount) throw old;
      f.items[k].select("Start");                 // 只放游標、不選取，避免誤刪符號
    } else {
      const c = ctx.document.sections; c.load("items"); await ctx.sync();
      if (c.items.length !== s.sections.length) throw old;
      c.items[k].body.paragraphs.getLast().getRange("End").select("End");
    }
    await ctx.sync();
  }

  /* ---- 版面備註：文字存在自訂 XML，用隱藏書籤對應版面 ---- */
  const NS = "urn:word-page-helper:notes", BM = /^_PHN/i;
  async function readNotes(ctx) {
    const part = ctx.document.customXmlParts.getByNamespace(NS).getOnlyItemOrNullObject(); part.load("id"); await ctx.sync();
    const map = {};
    if (part.isNullObject) return { part: null, map };
    const x = part.getXml(); await ctx.sync();
    const d = new DOMParser().parseFromString(x.value, "text/xml");
    [...d.getElementsByTagNameNS(NS, "n")].forEach(n => { map[n.getAttribute("id")] = n.textContent; });
    return { part, map };
  }
  async function writeNotes(ctx, part, map) {
    const ids = Object.keys(map);
    if (!ids.length) { if (part) part.delete(); return ctx.sync(); }
    const d = document.implementation.createDocument(NS, "notes", null);
    ids.forEach(id => { const n = d.createElementNS(NS, "n"); n.setAttribute("id", id); n.textContent = map[id]; d.documentElement.appendChild(n); });
    const x = new XMLSerializer().serializeToString(d);
    if (part) part.setXml(x); else ctx.document.customXmlParts.add(x);
    return ctx.sync();
  }
  /* 每則備註屬於哪一節。交界處的書籤會同時碰到前後兩節，所以比對書籤「起點」；仍分不出時取後面那節（備註都掛在節的開頭） */
  async function owners(ctx, c, ids) {
    const bm = ids.map(id => { const r = ctx.document.getBookmarkRangeOrNullObject(id); r.load("isEmpty"); return r; });
    await ctx.sync();
    const rel = bm.map(r => r.isNullObject ? null : c.items.map(q => r.getRange("Start").compareLocationWith(q.body.getRange())));
    await ctx.sync();
    const rank = { InsideStart: 3, Equal: 3, Inside: 3, ContainsStart: 3, InsideEnd: 1, AdjacentAfter: 1, AdjacentBefore: 2 }, out = {};
    ids.forEach((id, k) => {
      if (!rel[k]) return;
      let best = 0, at = -1;
      rel[k].forEach((v, i) => { const n = rank[v.value] || 0; if (n && n >= best) { best = n; at = i; } });
      if (at >= 0) out[id] = at;
    });
    return out;
  }
  async function notes(ctx, s) {
    const { map } = await readNotes(ctx), ids = Object.keys(map);
    s.sections.forEach(q => { q.notes = []; q.note = ""; }); s.orphans = [];
    if (!ids.length) return;
    const c = ctx.document.sections; c.load("items"); await ctx.sync();
    const own = await owners(ctx, c, ids);
    ids.forEach(id => { const q = s.sections[own[id]]; if (q) q.notes.push(id); else s.orphans.push({ id, text: map[id] }); });
    s.sections.forEach(q => { q.note = q.notes.map(n => map[n]).join("；"); });
  }
  async function setNote(ctx, s, i, text) {
    const c = ctx.document.sections; c.load("items"); await ctx.sync();
    if (c.items.length !== s.sections.length) throw new Stop("文件改過了，請先按「重新讀取」，再加備註。");
    const { part, map } = await readNotes(ctx), ids = s.sections[i].notes.slice();
    let id = ids.shift();
    if (text && !id) {
      const ps = c.items[i].body.paragraphs; ps.load("items/text"); await ctx.sync();
      // 空白段落的書籤沒有長度，容易落在兩節交界，所以優先掛在有文字的段落；掛完再確認位置正確
      const cand = [...ps.items.filter(p => !isBlank(p.text)).slice(0, 4), ps.items[0]].filter(Boolean);
      for (const p of cand) {
        const t = "_PHN" + Date.now().toString(36) + Math.floor(Math.random() * 1e6).toString(36);
        p.getRange("Content").insertBookmark(t); await ctx.sync();
        if ((await owners(ctx, c, [t]))[t] === i) { id = t; break; }
        ctx.document.deleteBookmark(t); await ctx.sync();
      }
      if (!id) throw new Stop("這個版面找不到可以掛備註的段落，所以沒有加上備註。請在這個版面加一行文字再試。");
    }
    const kill = ids; if (text) map[id] = text; else if (id) kill.push(id);
    kill.forEach(k => { delete map[k]; ctx.document.deleteBookmark(k); });
    await writeNotes(ctx, part, map);
  }
  async function dropNote(ctx, id) { const { part, map } = await readNotes(ctx); delete map[id]; await writeNotes(ctx, part, map); }

  async function cursorPage(ctx) { const p = ctx.document.getSelection().pages.getFirst(); p.load("index"); await ctx.sync(); return p.index; }

  root.Engine = { breaks, gotoBreak, notes, setNote, dropNote, cursorPage, fold, pageStyles, mark, support, scan, isolate, setLayout, pinNext, inspect, fix, locate, compare, isBlank, Stop, pageObj };
})(typeof window !== "undefined" ? window : globalThis);
