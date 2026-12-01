/*
 * 을피스 for Word — 문서 엔진
 * 을피스(HWP용)가 한글 프로그램에 내리던 커서·서식 명령(op 목록)을
 * 그대로 재생해서 Word용 OOXML(문단·표)로 만들어 줍니다.
 * 브라우저(Word 추가 기능)와 Node(미리보기·테스트) 양쪽에서 동작합니다.
 */
(function (root, factory) {
  if (typeof module === 'object' && module.exports) module.exports = factory();
  else root.EulfficeEngine = factory();
})(typeof self !== 'undefined' ? self : this, function () {
  'use strict';

  // ---------- 단위·표 변환 ----------
  const MM2TW = 1440 / 25.4;                 // mm -> twip
  const HWPU2TW = 1440 / 7200;               // HWPUNIT -> twip
  const BW_MM = [0.1, 0.12, 0.15, 0.2, 0.25, 0.3, 0.4, 0.5, 0.6, 0.7, 1.0, 1.5, 2.0, 3.0, 4.0, 5.0];
  const BTYPE = ['nil', 'single', 'dashed', 'dotted', 'dotDash', 'dotDotDash', 'dashed', 'dotted',
    'double', 'thinThickSmallGap', 'thickThinSmallGap', 'thinThickThinSmallGap', 'wave', 'doubleWave',
    'threeDEngrave', 'threeDEmboss', 'single', 'single'];

  const DEFAULT_FONT_MAP = {
    '맑은 고딕': 'Apple SD Gothic Neo',
    'HY헤드라인M': 'Apple SD Gothic Neo|b',
    '휴먼명조': 'AppleMyungjo',
    '한양신명조': 'AppleMyungjo',
    '신명조': 'AppleMyungjo',
    '신명 중명조': 'AppleMyungjo',
    'HY견명조': 'AppleMyungjo|b',
    '함초롬바탕': 'AppleMyungjo',
    '바탕': 'AppleMyungjo',
    '한양중고딕': 'Apple SD Gothic Neo',
    '중고딕': 'Apple SD Gothic Neo',
    'HY견고딕': 'Apple SD Gothic Neo|b',
    '견고딕': 'Apple SD Gothic Neo|b',
    '신명 태고딕': 'Apple SD Gothic Neo|b',
    '신명 태명조': 'AppleMyungjo|b',
    '함초롬돋움': 'Apple SD Gothic Neo',
    '돋움': 'Apple SD Gothic Neo',
    '굴림': 'Apple SD Gothic Neo',
    'HY중고딕': 'Apple SD Gothic Neo',
    '나눔고딕': 'Apple SD Gothic Neo',
    '윤고딕': 'Apple SD Gothic Neo',
  };

  const clone = (o) => JSON.parse(JSON.stringify(o));
  const DEF_RP = { font: '함초롬바탕', size: 10, bold: false, italic: false, underline: false, sup: false,
    color: null, shade: null, spacing: 0, ratio: 100, strike: false };
  const DEF_PP = { align: 'both', indent: 0, before: 0, after: 0, line: 160, left: 0, right: 0, tabs: null, shade: null };
  const defEdge = () => ({ t: 1, w: 1, c: [0, 0, 0] });

  // ---------- 모델 ----------
  class Para {
    constructor(pp, rp) { this.kind = 'p'; this.pp = clone(pp || DEF_PP); this.runs = []; this.mark = clone(rp || DEF_RP); }
    get length() { return this.runs.reduce((n, r) => n + (r.text ? r.text.length : 1), 0); }
    isEmpty() { return this.runs.length === 0; }
  }
  class Container { constructor(owner) { this.blocks = []; this.owner = owner || null; } }
  class Cell {
    constructor(table, r, c, rp, pp) {
      this.table = table; this.r = r; this.c = c; this.rs = 1; this.cs = 1;
      this.cont = new Container(this);
      this.cont.blocks.push(new Para(pp, rp));
      this.fill = null; this.va = 'center'; this.mar = null; this.diag = null; this.noWrap = false;
    }
  }
  class Table {
    constructor(cols, heights, rp, align, parentCont) {
      this.kind = 't'; this.cols = cols.map(Number); this.h = heights.map(Number);
      this.align = align; this.parent = parentCont; this.defMar = null; this.isShape = false;
      const R = this.h.length, C = this.cols.length;
      const cellPP = Object.assign(clone(DEF_PP), { align: 'both' });
      this.grid = [];
      for (let r = 0; r < R; r++) {
        const row = [];
        for (let c = 0; c < C; c++) row.push(new Cell(this, r, c, rp, cellPP));
        this.grid.push(row);
      }
      // 가로선 hE[r][c] (r=0..R), 세로선 vE[r][c] (c=0..C)
      this.hE = []; for (let r = 0; r <= R; r++) { const a = []; for (let c = 0; c < C; c++) a.push(defEdge()); this.hE.push(a); }
      this.vE = []; for (let r = 0; r < R; r++) { const a = []; for (let c = 0; c <= C; c++) a.push(defEdge()); this.vE.push(a); }
    }
    get R() { return this.h.length; } get C() { return this.cols.length; }
    anchors() {
      const out = [];
      for (let r = 0; r < this.R; r++) for (let c = 0; c < this.C; c++) {
        const k = this.grid[r][c]; if (k.r === r && k.c === c) out.push(k);
      }
      return out;
    }
    at(r, c) { r = Math.max(0, Math.min(this.R - 1, r)); c = Math.max(0, Math.min(this.C - 1, c)); return this.grid[r][c]; }
  }

  // ---------- 에뮬레이터 ----------
  class Emulator {
    constructor(opts) {
      this.opts = Object.assign({ today: new Date() }, opts || {});
      this.body = new Container('body');
      this.body.blocks.push(new Para());
      this.header = null; this.footer = null; this.pageSetup = null; this.pageNumber = false;
      this.cur = { cont: this.body, pi: 0, off: 0, rp: clone(DEF_RP), after: null };
      this.sel = null; this.warn = new Set(); this.pos = {}; this.savedBody = null;
      this.tables = [];
    }
    // ----- 기본 위치 함수 -----
    para() {
      const b = this.cur.cont.blocks[this.cur.pi];
      return b && b.kind === 'p' ? b : null;
    }
    cell() { const o = this.cur.cont.owner; return o instanceof Cell ? o : null; }
    table() { const c = this.cell(); return c ? c.table : null; }
    enterCell(cell, atEnd, gp) {
      this.cur.cont = cell.cont; this.cur.after = null; this.cur.gp = gp || [cell.r, cell.c];
      if (atEnd) {
        this.cur.pi = cell.cont.blocks.length - 1;
        while (this.cur.pi > 0 && cell.cont.blocks[this.cur.pi].kind !== 'p') this.cur.pi--;
        const p = this.para(); this.cur.off = p ? p.length : 0;
      } else { this.cur.pi = 0; while (cell.cont.blocks[this.cur.pi] && cell.cont.blocks[this.cur.pi].kind !== 'p') this.cur.pi++; this.cur.off = 0; }
      const p = this.para();
      this.cur.rp = clone(p ? this.rpAt(p, this.cur.off) : DEF_RP);
    }
    rpAt(p, off) {
      if (!p.runs.length) return p.mark;
      let n = 0;
      for (const r of p.runs) { const L = r.text ? r.text.length : 1; if (off <= n + L && off > n) return r.rp; n += L; }
      return off === 0 ? p.runs[0].rp : p.runs[p.runs.length - 1].rp;
    }
    // 표 뒤(같은 문단) 위치에서 글을 쓰려면 표 뒤에 문단을 만든다
    materialize() {
      if (!this.cur.after) return;
      const { cont, table } = this.cur.after;
      const i = cont.blocks.indexOf(table);
      const np = new Para(table.hostPP || DEF_PP, this.cur.rp);
      cont.blocks.splice(i + 1, 0, np);
      this.cur.cont = cont; this.cur.pi = i + 1; this.cur.off = 0; this.cur.after = null;
    }
    insertText(t) {
      if (t == null) return;
      t = String(t);
      const parts = t.split(/\r\n|\n|\r/);
      parts.forEach((s, i) => { if (i) this.breakPara(); if (s) this.insertRun({ text: s }); });
    }
    insertRun(run) {
      this.materialize();
      const p = this.para(); if (!p) return;
      run.rp = clone(this.cur.rp);
      // offset 위치에 끼워 넣기
      let n = 0, idx = p.runs.length;
      for (let i = 0; i < p.runs.length; i++) {
        const r = p.runs[i]; const L = r.text ? r.text.length : 1;
        if (this.cur.off <= n) { idx = i; break; }
        if (this.cur.off < n + L && r.text) {
          const a = r.text.slice(0, this.cur.off - n), b = r.text.slice(this.cur.off - n);
          p.runs.splice(i, 1, { text: a, rp: r.rp }, { text: b, rp: r.rp }); idx = i + 1; break;
        }
        n += L;
      }
      p.runs.splice(idx, 0, run);
      this.cur.off += run.text ? run.text.length : 1;
    }
    breakPara() {
      if (this.cur.after) { this.materialize(); return; }
      const p = this.para(); if (!p) return;
      const np = new Para(p.pp, this.cur.rp);
      // 커서 뒤 글자는 다음 문단으로
      let n = 0; const keep = [], move = [];
      for (const r of p.runs) {
        const L = r.text ? r.text.length : 1;
        if (n + L <= this.cur.off) keep.push(r);
        else if (n >= this.cur.off) move.push(r);
        else { keep.push({ text: r.text.slice(0, this.cur.off - n), rp: r.rp }); move.push({ text: r.text.slice(this.cur.off - n), rp: r.rp }); }
        n += L;
      }
      p.runs = keep; np.runs = move;
      if (!keep.length) p.mark = clone(this.cur.rp);
      this.cur.cont.blocks.splice(this.cur.pi + 1, 0, np);
      this.cur.pi += 1; this.cur.off = 0;
    }
    // ----- 서식 적용 대상 -----
    selCells() {
      if (!this.sel) return null;
      const t = this.sel.table; let [r0, c0] = this.sel.a, [r1, c1] = this.sel.b;
      if (this.sel.all) { r0 = 0; c0 = 0; r1 = t.R - 1; c1 = t.C - 1; }
      let R0 = Math.min(r0, r1), R1 = Math.max(r0, r1), C0 = Math.min(c0, c1), C1 = Math.max(c0, c1);
      // 병합 셀을 포함하도록 확장
      for (let changed = true; changed;) {
        changed = false;
        for (let r = R0; r <= R1; r++) for (let c = C0; c <= C1; c++) {
          const k = t.grid[r][c];
          if (k.r < R0) { R0 = k.r; changed = true; } if (k.c < C0) { C0 = k.c; changed = true; }
          if (k.r + k.rs - 1 > R1) { R1 = k.r + k.rs - 1; changed = true; } if (k.c + k.cs - 1 > C1) { C1 = k.c + k.cs - 1; changed = true; }
        }
      }
      const cells = [];
      for (let r = R0; r <= R1; r++) for (let c = C0; c <= C1; c++) { const k = t.grid[r][c]; if (k.r === r && k.c === c) cells.push(k); }
      return { t, R0, R1, C0, C1, cells };
    }
    targetParas() {
      const s = this.selCells();
      if (s) { const out = []; s.cells.forEach(k => k.cont.blocks.forEach(b => { if (b.kind === 'p') out.push(b); })); return out; }
      if (this.cur.after) return [];
      const p = this.para(); return p ? [p] : [];
    }
    charFmt(fn) {
      const s = this.selCells();
      if (s) {
        s.cells.forEach(k => k.cont.blocks.forEach(b => { if (b.kind === 'p') { fn(b.mark); b.runs.forEach(r => fn(r.rp)); } }));
        fn(this.cur.rp);
        return;
      }
      fn(this.cur.rp);
      const p = this.para(); if (p && p.isEmpty()) fn(p.mark);
    }
    paraFmt(fn) { this.targetParas().forEach(p => fn(p.pp)); if (this.cur.after && this.cur.after.table) fn(this.cur.after.table.hostPP || (this.cur.after.table.hostPP = clone(DEF_PP))); }
    cellRect() {
      const s = this.selCells(); if (s) return s;
      const k = this.cell(); if (!k) return null;
      return { t: k.table, R0: k.r, R1: k.r + k.rs - 1, C0: k.c, C1: k.c + k.cs - 1, cells: [k] };
    }
    edges(rect, side, fn) {
      const { t, R0, R1, C0, C1 } = rect;
      if (side === 't') for (let c = C0; c <= C1; c++) fn(t.hE[R0][c]);
      if (side === 'b') for (let c = C0; c <= C1; c++) fn(t.hE[R1 + 1][c]);
      if (side === 'l') for (let r = R0; r <= R1; r++) fn(t.vE[r][C0]);
      if (side === 'r') for (let r = R0; r <= R1; r++) fn(t.vE[r][C1 + 1]);
      if (side === 'h') for (let r = R0 + 1; r <= R1; r++) for (let c = C0; c <= C1; c++) fn(t.hE[r][c]);
      if (side === 'v') for (let r = R0; r <= R1; r++) for (let c = C0 + 1; c <= C1; c++) fn(t.vE[r][c]);
    }
    border4(vals, key) {
      const rect = this.cellRect(); if (!rect) return;
      ['t', 'b', 'l', 'r'].forEach((s, i) => { if (vals[i] != null) this.edges(rect, s, e => { e[key] = vals[i]; }); });
    }
    // ----- 표 -----
    createTable(cols, heights) {
      if (!Array.isArray(cols) || !Array.isArray(heights) || !cols.length || !heights.length) { this.warn.add('표 크기 오류'); return; }
      if (this.sel) this.sel = null;
      let cont, idx, hostPP;
      if (this.cur.after) { cont = this.cur.after.cont; idx = cont.blocks.indexOf(this.cur.after.table) + 1; hostPP = this.cur.after.table.hostPP || DEF_PP; }
      else {
        cont = this.cur.cont; const p = this.para(); hostPP = p ? p.pp : DEF_PP;
        if (p && p.isEmpty()) { idx = this.cur.pi; cont.blocks.splice(idx, 1); }
        else if (p) {
          // 문단 중간/끝에 표: 커서 뒤 글자는 표 뒤 문단으로
          if (this.cur.off < p.length) { this.breakPara(); this.cur.pi -= 1; }
          idx = this.cur.pi + 1;
        } else idx = cont.blocks.length;
      }
      const t = new Table(cols, heights, this.cur.rp, hostPP.align, cont);
      t.hostPP = clone(hostPP);
      cont.blocks.splice(idx, 0, t);
      this.tables.push(t);
      this.enterCell(t.grid[0][0]);
      return t;
    }
    exitTable() {
      const t = this.table(); if (!t) { const p = this.para(); if (p) this.cur.off = p.length; return; }
      this.sel = null;
      this.cur.after = { cont: t.parent, table: t };
      this.cur.cont = t.parent; this.cur.pi = -1;
    }
    order(t) { return t.anchors(); }
    gp() { const k = this.cell(); let [r, c] = this.cur.gp || [k.r, k.c]; if (this.cell() && (k.table.grid[r] || [])[c] !== k) { r = k.r; c = k.c; } return [r, c]; }
    // 한글처럼 '칸 위치' 기준으로 이동: 세로 병합 셀은 걸친 줄마다 한 번씩 들른다
    nextCell(append) {
      const k = this.cell(); if (!k) return;
      const t = k.table;
      if (this.sel && this.sel.extend) { this.moveSel(0, 1); return; }
      let [r] = this.gp(), c = k.c + k.cs;
      if (c >= t.C) { r += 1; c = 0; }
      if (r >= t.R) { if (!append) return; this.appendRow(t); r = t.R - 1; c = 0; }
      this.enterCell(t.grid[r][c], false, [r, c]);
    }
    prevCell() {
      const k = this.cell(); if (!k) return;
      if (this.sel && this.sel.extend) { this.moveSel(0, -1); return; }
      const t = k.table; let [r] = this.gp(), c = k.c - 1;
      if (c < 0) { r -= 1; c = t.C - 1; }
      if (r < 0) return;
      const n = t.grid[r][c]; this.enterCell(n, false, [r, n.c]);
    }
    appendRow(t) {
      const r = t.R - 1, nr = t.R, row = [];
      t.h.push(t.h[r]);
      for (let c = 0; c < t.C; c++) {
        const src = t.grid[r][c];
        if (src.r === r && src.c === c || src.c === c) {
          const cs = src.r === r ? src.cs : 1;
          const p0 = src.cont.blocks.find(b => b.kind === 'p');
          const k = new Cell(t, nr, c, p0 ? p0.runs.length ? p0.runs[0].rp : p0.mark : DEF_RP, p0 ? p0.pp : DEF_PP);
          k.cs = src.r === r ? cs : 1; k.fill = src.fill; k.va = src.va; k.mar = src.mar;
          row[c] = k;
          for (let j = 1; j < k.cs; j++) row[c + j] = k;
          c += k.cs - 1;
        } else row[c] = row[c] || new Cell(t, nr, c, DEF_RP, DEF_PP);
      }
      t.grid.push(row);
      t.hE.push(t.hE[nr].map(e => clone(e)));
      t.vE.push(t.vE[r].map(e => clone(e)));
    }
    moveSel(dr, dc) {
      const t = this.sel.table; const [r, c] = this.sel.b;
      const k = t.grid[r][c];
      let nr = r, nc = c;
      if (dr > 0) nr = Math.min(t.R - 1, k.r + k.rs); if (dr < 0) nr = Math.max(0, k.r - 1);
      if (dc > 0) nc = Math.min(t.C - 1, k.c + k.cs); if (dc < 0) nc = Math.max(0, k.c - 1);
      this.sel.b = [nr, nc];
    }
    moveCell(dir) {
      const k = this.cell(); if (!k) return;
      const t = k.table;
      if (this.sel && this.sel.extend) {
        const [r, c] = this.sel.b;
        if (dir === 'down') return this.moveSel(1, 0);
        if (dir === 'up') return this.moveSel(-1, 0);
        if (dir === 'left') return this.moveSel(0, -1);
        if (dir === 'right') return this.moveSel(0, 1);
        if (dir === 'rowStart') this.sel.b = [r, 0];
        if (dir === 'rowEnd') this.sel.b = [r, t.C - 1];
        if (dir === 'colTop') this.sel.b = [0, c];
        if (dir === 'colBottom') this.sel.b = [t.R - 1, c];
        return;
      }
      let [r, c] = this.gp();
      if (dir === 'down') { if (k.r + k.rs < t.R) r = k.r + k.rs; }
      if (dir === 'up') { if (k.r > 0) r = k.r - 1; }
      if (dir === 'left') { if (k.c > 0) c = k.c - 1; }
      if (dir === 'right') { if (k.c + k.cs < t.C) c = k.c + k.cs; }
      if (dir === 'rowStart') c = 0;
      if (dir === 'rowEnd') c = t.C - 1;
      if (dir === 'colTop') r = 0;
      if (dir === 'colBottom') r = t.R - 1;
      this.enterCell(t.grid[r][c], false, [r, c]);
    }
    cellBlock() {
      const k = this.cell(); if (!k) return;
      if (!this.sel) this.sel = { table: k.table, a: this.gp(), b: this.gp(), extend: false, all: false };
      else this.cellBlockExtend();
    }
    cellBlockExtend() {
      const k = this.cell(); if (!k) return;
      if (!this.sel) { this.sel = { table: k.table, a: this.gp(), b: this.gp(), extend: true, all: false }; return; }
      if (!this.sel.extend) this.sel.extend = true; else this.sel.all = true;
    }
    cancel() {
      if (this.sel) {
        const t = this.sel.table, [r, c] = this.sel.b; this.sel = null;
        if (this.cell() && this.cell().table === t) this.enterCell(t.grid[r][c], false, [r, c]);
      }
    }
    merge() {
      const s = this.selCells(); this.sel = null; if (!s) return;
      const { t, R0, R1, C0, C1 } = s; const a = t.grid[R0][C0];
      for (let r = R0; r <= R1; r++) for (let c = C0; c <= C1; c++) {
        const k = t.grid[r][c];
        if (k !== a && k.r === r && k.c === c) {
          const nonEmpty = k.cont.blocks.filter(b => !(b.kind === 'p' && b.isEmpty()));
          if (nonEmpty.length) a.cont.blocks.push(...nonEmpty);
        }
        t.grid[r][c] = a;
      }
      // 첫 빈 문단 정리
      if (a.cont.blocks.length > 1 && a.cont.blocks[0].kind === 'p' && a.cont.blocks[0].isEmpty() && a.cont.blocks.some((b, i) => i > 0 && b.kind === 'p')) {
        /* 빈 첫 문단은 유지(한글과 동일) */
      }
      a.rs = R1 - R0 + 1; a.cs = C1 - C0 + 1;
      this.enterCell(a);
    }
    rowOps(kind) {
      const k = this.cell(); if (!k) return; const t = k.table;
      if (kind === 'deleteRow' && t.R > 1) {
        const r = k.r;
        // 병합이 걸친 행은 건너뜀(단순화)
        if (t.grid[r].some(x => x.rs > 1 || x.r !== r)) { this.warn.add('병합된 행 삭제 생략'); return; }
        t.grid.splice(r, 1); t.h.splice(r, 1); t.hE.splice(r + 1, 1); t.vE.splice(r, 1);
        for (let i = r; i < t.R; i++) t.grid[i].forEach(x => { if (x.r === i + 1) x.r = i; });
        this.enterCell(t.grid[Math.min(r, t.R - 1)][0]);
      } else if (kind === 'insertBelow') {
        if (k.r + k.rs === t.R) { this.appendRow(t); } else this.warn.add('중간 행 추가 생략');
      }
    }
    cellByListId(id) {
      // 한글의 셀 목록 번호(문서 첫 표 기준: 2부터 행 우선 순서) 근사
      let n = 2;
      for (const t of this.tables) {
        const list = t.anchors();
        if (id < n + list.length) return list[id - n] || null;
        n += list.length;
      }
      return null;
    }
    // ----- 도형(글상자) → 1칸 표로 근사 -----
    shapeBox(wmm, hmm, lineW, fill, lineColor) {
      const t = this.createTable([wmm], [hmm]); if (!t) return;
      t.isShape = true;
      const e = { t: 1, w: lineW != null ? lineW : 1, c: lineColor || [0, 0, 0] };
      t.hE.forEach(a => a.forEach((x, i) => Object.assign(a[i], e))); t.vE.forEach(a => a.forEach((x, i) => Object.assign(a[i], e)));
      if (fill) t.grid[0][0].fill = fill;
      t.pendingShape = true;
      // 한글: 도형 생성 직후 커서는 도형 밖 → 도형텍스트입력으로 안에 들어감
      this.shapeTable = t; this.exitTable();
    }
    // ----- 날짜 -----
    dateStr(kind) {
      const d = new Date(this.opts.today), W = '일월화수목금토';
      const y = d.getFullYear(), m = d.getMonth() + 1, dd = d.getDate(), w = W[d.getDay()];
      const add = (days) => { const x = new Date(d); x.setDate(x.getDate() + days); return x; };
      const md = (x) => `${x.getMonth() + 1}. ${x.getDate()}.(${W[x.getDay()]})`;
      switch (kind) {
        case '오늘날짜': return `${y}. ${m}. ${dd}.(${w})`;
        case '오늘날짜무공백': return `${y}.${m}.${dd}.(${w})`;
        case '오늘날짜바': return `${y}-${String(m).padStart(2, '0')}-${String(dd).padStart(2, '0')}`;
        case '오늘날짜숫자만': return `${y}. ${m}. ${dd}.`;
        case '오늘날짜한글숫자만': return `${y}년 ${m}월 ${dd}일`;
        case '오늘날짜월일요일무공백': return `${m}.${dd}.(${w})`;
        case '오늘날짜기준': return `(${y}. ${m}. ${dd}. 기준)`;
        case '다음주간': case '다음주간월일요일': {
          const off = ((8 - d.getDay()) % 7) || 7; const s = add(off), e = add(off + 4); return `${md(s)} ~ ${md(e)}`;
        }
        case '다음월간월일요일': {
          const s = new Date(y, m, 1), e = new Date(y, m + 1, 0); return `${md(s)} ~ ${md(e)}`;
        }
        default: return `${y}. ${m}. ${dd}.(${w})`;
      }
    }
    // ----- op 실행 -----
    run(ops) { for (const op of ops) { try { this.step(op); } catch (e) { this.warn.add('오류: ' + (op[1] || op[0]) + ' ' + e.message); } } return this; }
    step(op) {
      const [kind, name, ...a] = op;
      if (kind === 'RUN') return this.action(name);
      if (kind === 'MOVEPOS') return this.movePos(name);
      if (kind === 'GETPOS') { this.pos[name] = this.snapshot(); return; }
      if (kind === 'MKPOS') { this.pos[name] = { listId: a[0] }; return; }
      if (kind === 'POSSET') { const p = this.pos[name] || (this.pos[name] = {}); if (a[0] === 'List') p.listId = a[1]; return; }
      if (kind === 'SETPOS') return this.restore(this.pos[name]);
      if (kind === 'RAW') { this.warn.add('미지원 동작: ' + name); return; }
      if (kind === 'P') return this.prim(name, a);
    }
    snapshot() { return { cont: this.cur.cont, pi: this.cur.pi, off: this.cur.off, after: this.cur.after, rp: clone(this.cur.rp) }; }
    restore(p) {
      if (!p) return;
      if (p.listId != null && !p.cont) { const k = this.cellByListId(p.listId); if (k) this.enterCell(k); return; }
      this.cur.cont = p.cont; this.cur.pi = Math.min(p.pi, p.cont.blocks.length - 1); this.cur.off = p.off; this.cur.after = p.after;
      const pp = this.para(); if (pp) this.cur.off = Math.min(this.cur.off, pp.length);
    }
    movePos(n) {
      const m = { 100: 'left', 101: 'right', 102: 'up', 103: 'down', 104: 'rowStart', 105: 'rowEnd', 106: 'colTop', 107: 'colBottom' };
      if (m[n]) return this.moveCell(m[n]);
      if (n === 23) return this.exitTable();
      if (n === 3 || n === 5) { // 문서 끝
        if (this.cur.cont !== this.body && !this.inHeader) { while (this.table()) this.exitTable(); }
        return;
      }
      if (n === 7) { const p = this.para(); if (p) this.cur.off = p.length; return; }
      if (n === 6) { this.cur.off = 0; return; }
      // 2(문서 처음) 등은 삽입 위치를 벗어나므로 무시
    }
    action(n) {
      switch (n) {
        case 'BreakPara': return this.breakPara();
        case 'BreakPage': this.insertRun({ br: 'page' }); return;
        case 'InsertTab': return this.insertRun({ text: '\t' });
        case 'InsertFixedWidthSpace': return this.insertRun({ text: ' ' });
        case 'TableCellBlock': return this.cellBlock();
        case 'TableCellBlockExtend': return this.cellBlockExtend();
        case 'TableCellBlockRow': { const k = this.cell(); if (k) this.sel = { table: k.table, a: [k.r, 0], b: [k.r, k.table.C - 1], extend: true }; return; }
        case 'Cancel': return this.cancel();
        case 'TableMergeCell': return this.merge();
        case 'TableRightCellAppend': return this.nextCell(true);
        case 'TableRightCell': return this.nextCell(false);
        case 'TableLeftCell': return this.prevCell();
        case 'TableUpperCell': return this.moveCell('up');
        case 'TableLowerCell': return this.moveCell('down');
        case 'TableColBegin': return this.moveCell('rowStart');
        case 'TableDeleteRow': return this.rowOps('deleteRow');
        case 'TableInsertLowerRow': return this.rowOps('insertBelow');
        case 'ParagraphShapeAlignCenter': return this.paraFmt(p => p.align = 'center');
        case 'ParagraphShapeAlignJustify': return this.paraFmt(p => p.align = 'both');
        case 'ParagraphShapeAlignRight': return this.paraFmt(p => p.align = 'right');
        case 'ParagraphShapeAlignLeft': return this.paraFmt(p => p.align = 'left');
        case 'ParagraphShapeAlignDistribute': return this.paraFmt(p => p.align = 'distribute');
        case 'ParagraphShapeIncreaseLineSpacing': return this.paraFmt(p => p.line += 10);
        case 'ParagraphShapeDecreaseLineSpacing': return this.paraFmt(p => p.line = Math.max(50, p.line - 10));
        case 'CharShapeBold': { const on = !this.cur.rp.bold; return this.charFmt(r => r.bold = on); }
        case 'CharShapeItalic': { const on = !this.cur.rp.italic; return this.charFmt(r => r.italic = on); }
        case 'CharShapeUnderline': { const on = !this.cur.rp.underline; return this.charFmt(r => r.underline = on); }
        case 'CharShapeSuperscript': { const on = !this.cur.rp.sup; return this.charFmt(r => r.sup = on); }
        case 'CharShapeNormal': case 'CharShaepeNormal': return this.charFmt(r => { r.bold = r.italic = r.underline = r.sup = r.strike = false; });
        case 'CharShapeSpacingDecrease': return this.charFmt(r => r.spacing -= 1);
        case 'CharShapeSpacingIncrease': return this.charFmt(r => r.spacing += 1);
        case 'CharShapeTextColorRed': return this.charFmt(r => r.color = [255, 0, 0]);
        case 'MoveRight': {
          if (this.cur.after) return;
          const p = this.para(), k = this.cell();
          if (k && p && this.cur.off >= p.length) { this.exitTable(); return; }
          if (p) this.cur.off = Math.min(p.length, this.cur.off + 1); return;
        }
        case 'MoveLeft': if (this.cur.off > 0) this.cur.off--; return;
        case 'MoveLineEnd': case 'MoveListEnd': { const p = this.para(); if (p) this.cur.off = p.length; return; }
        case 'CloseEx': {
          if (this.inHeader) { this.inHeader = false; Object.assign(this.cur, this.savedBody); return; }
          if (this.shapeEditing) { this.shapeEditing = false; this.exitTable(); return; }
          if (this.table()) this.exitTable(); return;
        }
        case 'Delete': case 'DeleteBack': {
          const p = this.para(); if (!p || !p.runs.length) return;
          const r = p.runs[p.runs.length - 1];
          if (n === 'DeleteBack' && this.cur.off === p.length && r.text) { r.text = r.text.slice(0, -1); if (!r.text) p.runs.pop(); this.cur.off--; }
          return;
        }
        case 'SelectAll': if (this.inHeader && this.header) { this.header.blocks = [new Para()]; this.cur.cont = this.header; this.cur.pi = 0; this.cur.off = 0; } return;
        case 'ShapeObjAttachTextBox': return this.prim('도형텍스트입력', []);
        default:
          if (/^(TableResize|TableInsertComma|ParagraphShapeIndentAtCaret|TableDistribute|MovePage|Select|MoveSel|Copy|Cut|Paste|FileSave|HeaderFooterDelete|MoveNext|MovePrev)/.test(n)) return;
          this.warn.add('미지원 명령: ' + n);
      }
    }
    setFont(f) { this.charFmt(r => r.font = f); }
    prim(n, a) {
      const rgb = (i) => [a[i], a[i + 1], a[i + 2]];
      switch (n) {
        case '문장': return this.insertText(a[0]);
        case '문장쌈': this.insertText(a[0]); this.insertText(a[1]); this.cur.off -= String(a[1]).length; return;
        case '표오른쪽': for (let i = 0; i < (a[0] || 1); i++) this.nextCell(true); return;
        case '표왼쪽': for (let i = 0; i < (a[0] || 1); i++) this.prevCell(); return;
        case '표아래쪽': for (let i = 0; i < (a[0] || 1); i++) this.moveCell('down'); return;
        case '표위쪽': for (let i = 0; i < (a[0] || 1); i++) this.moveCell('up'); return;
        case '표처음': this.moveCell('colTop'); this.moveCell('rowStart'); return;
        case '표끝': this.moveCell('rowEnd'); this.moveCell('colBottom'); return;
        case '표오른쪽끝': return this.moveCell('rowEnd');
        case '표왼쪽끝': return this.moveCell('rowStart');
        case '엔터': for (let i = 0; i < (a[0] == null ? 1 : a[0]); i++) this.breakPara(); return;
        case '페이지엔터': this.insertRun({ br: 'page' }); return;
        case '탭': return this.insertRun({ text: '\t' });
        case '글자크기': return this.charFmt(r => r.size = a[0]);
        case '글자크게': return this.charFmt(r => r.size += 1);
        case '글자작게': return this.charFmt(r => r.size = Math.max(1, r.size - 1));
        case '폰트': return this.setFont(a[0]);
        case '휴먼명조': return this.setFont('휴먼명조');
        case '중고딕': return this.setFont('한양중고딕');
        case '신명조': return this.setFont('한양신명조');
        case '견고딕': return this.setFont('HY견고딕');
        case '견명조': return this.setFont('HY견명조');
        case '신명태고딕': return this.setFont('신명 태고딕');
        case '신명태명조': return this.setFont('신명 태명조');
        case '신명중명조': return this.setFont('신명 중명조');
        case '타임즈뉴로만': return this.setFont('Times New Roman');
        case '진하게': return this.charFmt(r => { r.bold = true; r.italic = r.underline = r.sup = false; });
        case '기본글자': return this.charFmt(r => { r.bold = r.italic = r.underline = r.sup = r.strike = false; });
        case '밑줄': { const on = !this.cur.rp.underline; return this.charFmt(r => r.underline = on); }
        case '이탤릭': { const on = !this.cur.rp.italic; return this.charFmt(r => r.italic = on); }
        case '윗첨자': { const on = !this.cur.rp.sup; return this.charFmt(r => r.sup = on); }
        case '글자색': return this.charFmt(r => r.color = rgb(0));
        case '글자음영': return this.charFmt(r => r.shade = (a[0] >= 0xFFFFFFFF || a[0] < 0) ? null : [a[0] & 255, (a[0] >> 8) & 255, (a[0] >> 16) & 255]);
        case '글자간격': return this.charFmt(r => r.spacing = a[0]);
        case '글자장평': return this.charFmt(r => r.ratio = a[0]);
        case '글자그림자': case '글자그림자색상': case '자간헌터': case '글자스타일': case '셀한줄': case '고정여백': return;
        case '문장풀':
          this.charFmt(r => { r.font = a[0]; r.size = a[1]; r.bold = a[2] === 1; r.italic = r.underline = r.sup = false; });
          this.paraFmt(p => p.align = a[3] === 1 ? 'center' : 'both');
          return this.insertText(a[4]);
        case '가운데정렬': return this.paraFmt(p => p.align = 'center');
        case '기본정렬': return this.paraFmt(p => p.align = 'both');
        case '오른쪽정렬': return this.paraFmt(p => p.align = 'right');
        case '왼쪽정렬': return this.paraFmt(p => p.align = 'left');
        case '배분정렬': return this.paraFmt(p => p.align = 'distribute');
        case '줄간격': return this.paraFmt(p => p.line = a[0]);
        case '문단위': return this.paraFmt(p => p.before = a[0]);
        case '문단아래': return this.paraFmt(p => p.after = a[0]);
        case '내어쓰기': return this.paraFmt(p => p.indent = a[0]);
        case '문단여백': return this.paraFmt(p => { p.left = a[0]; p.right = a[1]; });
        case '문단음영': return this.paraFmt(p => p.shade = typeof a[0] === 'number' ? [a[0] & 255, (a[0] >> 8) & 255, (a[0] >> 16) & 255] : null);
        case '탭점선설정': return this.paraFmt(p => p.tabs = [{ pos: Math.round(a[0] * HWPU2TW), leader: 'dot', align: 'right' }]);
        case '탭점선제거': return this.paraFmt(p => p.tabs = null);
        case '표만들기': return void this.createTable(a[0], a[1]);
        case '셀선택': this.cellBlock(); this.cellBlockExtend(); return;
        case '표전체': case '셀전체': this.cellBlock(); this.cellBlockExtend(); if (this.sel) this.sel.all = true; return;
        case '셀병합': return this.merge();
        case '캔슬': return this.cancel();
        case '표나가기': this.exitTable(); this.breakPara(); this.paraFmt(p => p.align = 'both'); return;
        case '표나가기2': this.exitTable(); this.breakPara(); this.paraFmt(p => p.align = 'both'); return;
        case '표나가기0': return this.exitTable();
        case '표탈출': this.exitTable(); return;
        case '표테두리타입': return this.border4(a, 't');
        case '표테두리굵기': return this.border4(a, 'w');
        case '표테두리색': { const c = rgb(0); return this.border4([c, c, c, c], 'c'); }
        case '표테두리단일선': case '표단일선': {
          const rect = this.cellRect(); if (!rect) return;
          const s = { '상': 't', '하': 'b', '좌': 'l', '우': 'r' }[a[0]]; if (!s) return;
          return this.edges(rect, s, e => { e.w = a[1]; e.t = a[2]; });
        }
        case '표테두리단일선색': {
          const rect = this.cellRect(); if (!rect) return;
          const s = { '상': 't', '하': 'b', '좌': 'l', '우': 'r' }[a[0]]; if (!s) return;
          return this.edges(rect, s, e => { e.c = [a[1], a[2], a[3]]; });
        }
        case '표테두리단일선없음': return;
        case '표내부선타입': { const r = this.cellRect(); if (!r) return; this.edges(r, 'h', e => e.t = a[0]); this.edges(r, 'v', e => e.t = a[1]); return; }
        case '표내부선굵기': { const r = this.cellRect(); if (!r) return; this.edges(r, 'h', e => e.w = a[0]); this.edges(r, 'v', e => e.w = a[1]); return; }
        case '표내부선색': { const r = this.cellRect(); if (!r) return; const c = rgb(0); this.edges(r, 'h', e => e.c = c); this.edges(r, 'v', e => e.c = c); return; }
        case '셀하단기본선': case '셀하단굵은선': case '셀하단이중선': return;
        case '표배경색': { const r = this.cellRect(); if (r) r.cells.forEach(k => k.fill = rgb(0)); return; }
        case '표배경제거': { const r = this.cellRect(); if (r) r.cells.forEach(k => k.fill = null); return; }
        case '표배경그라데이션': { const r = this.cellRect(); if (r) r.cells.forEach(k => k.fill = Array.isArray(a[0]) ? a[0] : [230, 230, 230]); return; }
        case '셀여백제로': { const t = this.table(); if (!t) return; const r = this.selCells(); if (r) r.cells.forEach(k => k.mar = [0, 0, 0, 0]); else t.defMar = [0, 0, 0, 0]; return; }
        case '셀여백지정': { const r = this.cellRect(); if (r) r.cells.forEach(k => k.mar = [a[0], a[1], a[2], a[3]]); return; }
        case '표밖여백제로': case '표너비줄이기': case '표높이줄이기': return;
        case '셀세로정렬': { const r = this.cellRect(); if (r) r.cells.forEach(k => k.va = ['top', 'center', 'bottom'][a[0]] || 'center'); return; }
        case '셀높이지정': { const k = this.cell(); if (k && typeof a[0] === 'number') k.table.h[k.r] = a[0]; return; }
        case '대각선': { const r = this.cellRect(); if (r) r.cells.forEach(k => k.diag = { dir: a[0] === '앞' ? 'tr2bl' : 'tl2br', w: a[1] }); return; }
        case '셀이동': { const k = this.cellByListId(a[0]); if (k) { this.sel = null; this.enterCell(k); } else this.warn.add('셀 이동 실패'); return; }
        case '셀나누기': this.warn.add('셀 나누기 생략'); return;
        case '마크다운응용': case '기본서식마크다운응용': return this.run(markdownOps(a[0] || ''));
        case '마크다운': case '산인공마크다운': case '기본서식마크다운': {
          // 지금까지 쓴 글 전체를 간편 문법으로 보고 다시 그린다
          const text = this.body.blocks.filter(b => b.kind === 'p').map(b => b.runs.map(r => r.text || '').join('')).join('\n');
          this.body.blocks = [new Para()]; this.cur = { cont: this.body, pi: 0, off: 0, rp: clone(DEF_RP), after: null }; this.sel = null;
          return this.run(markdownOps(text));
        }
        case '제목셀반복': { const t = this.table(); if (t) t.headerRow = true; return; }
        case '새창': return;
        case '문서여백': case '문서여백새페이지': case '문서여백A4': this.pageSetup = { l: a[0], r: a[1], t: a[2], b: a[3], h: a[4], f: a[5], landscape: false }; return;
        case '문서여백A4가로': this.pageSetup = { l: a[0], r: a[1], t: a[2], b: a[3], h: a[4], f: a[5], landscape: true }; return;
        case '머릿말': case '꼬릿말': case '꼬리말': {
          const key = n === '머릿말' ? 'header' : 'footer';
          if (!this[key]) { this[key] = new Container(key); this[key].blocks.push(new Para()); }
          this.savedBody = { cont: this.cur.cont, pi: this.cur.pi, off: this.cur.off, after: this.cur.after, rp: clone(this.cur.rp) };
          this.inHeader = true; this.cur.cont = this[key]; this.cur.pi = this[key].blocks.length - 1; this.cur.after = null;
          const p = this.para(); this.cur.off = p ? p.length : 0; this.cur.rp = clone(DEF_RP); return;
        }
        case '쪽번호': case '쪽새번호': this.pageNumber = true; return;
        case '쪽번호숨기기': case '쪽번호보이기': case '쪽번호초기화': return;
        case '사진넣기절대값': case '사진넣기': case '글자취급이미지': case '글자취급이미지2': case '로고절대값': case '사진넣기그냥': {
          const img = a[0] && a[0].img ? a[0].img : '';
          const arrow = /순서도우|우삼각|우화살표|화살표이미지/.test(img) ? '▶' : /순서도좌|좌화살표/.test(img) ? '◀' : /순서도상|상화살표/.test(img) ? '▲' : /순서도하|아래화살표|하화살표/.test(img) ? '▼' : null;
          if (arrow) { const keep = clone(this.cur.rp); this.charFmt(r => { r.size = 12; r.color = [127, 127, 127]; }); this.paraFmt(p => p.align = 'center'); this.insertText(arrow); this.cur.rp = keep; }
          else this.warn.add('그림(로고 등)은 넣지 않음');
          return;
        }
        case '사진넣기배경': case '사진넣기절대값배경': this.warn.add('배경 그림 생략'); return;
        case '도형네모': return this.shapeBox(a[0] / 283.465, a[1] / 283.465, 1, [255, 255, 255]);
        case '도형원': case '도형네모복합': case '도형네모복합2': case '도형':
          return this.shapeBox(a[0], a[1], typeof a[2] === 'number' ? Math.min(15, Math.round(a[2] / 28)) : 1,
            Array.isArray(a[3]) ? a[3] : [255, 255, 255], Array.isArray(a[5]) ? a[5] : Array.isArray(a[4]) ? a[4] : null);
        case '도형글상자좁게': case '도형그림자': case '도형선색': case '도형높이': return;
        case '도형텍스트입력': {
          const t = this.shapeTable || (this.cur.after && this.cur.after.table);
          if (t) { this.shapeEditing = true; this.enterCell(t.grid[0][0]); }
          return;
        }
        case '도형나가기': case '도형나가기2': this.shapeEditing = false; if (this.table()) this.exitTable(); return;
        case '필드심기': return this.insertText(a[1] || a[0] || '');
        case '오늘날짜': case '오늘날짜무공백': case '오늘날짜바': case '오늘날짜숫자만': case '오늘날짜한글숫자만':
        case '오늘날짜월일요일무공백': case '오늘날짜기준': case '다음주간': case '다음주간월일요일': case '다음월간월일요일':
          return this.insertText(this.dateStr(n));
        case '원글자': {
          // 앞 글자를 동그라미 안에 넣기(Word '원 문자' 필드)
          const p = this.para(); if (!p || !p.runs.length) return;
          const r = p.runs[p.runs.length - 1]; if (!r.text) return;
          const ch = r.text.slice(-1); r.text = r.text.slice(0, -1); if (!r.text) p.runs.pop();
          p.runs.push({ text: ch, rp: clone(r.rp), field: `EQ \\o\\ac(○,${ch})` }); return;
        }
        case '백스페이스': return this.action('DeleteBack');
        case '딜리트': return;
        case '문서처음': case '엔드': case '현재위치': case '블록첫위치': case '블록끝위치': case '블록스캔': case '복사': case '취소': case '재실행': return;
        default: this.warn.add('미지원 기능: ' + n);
      }
    }
  }

  // ---------- 간편 문법(마크다운) → 보고서 ----------
  // 을피스의 '마크다운' 규칙을 옮긴 것: 각 줄을 '키워드:내용'으로 적는다.
  const P = (n, ...a) => ['P', n, ...a];
  const RESET = [P('기본글자'), P('글자간격', 0), P('기본정렬'), P('줄간격', 160), P('글자장평', 100), P('글자음영', 4294967295), P('문단여백', 0, 0)];
  const ROMAN = ['', 'Ⅰ', 'Ⅱ', 'Ⅲ', 'Ⅳ', 'Ⅴ', 'Ⅵ', 'Ⅶ', 'Ⅷ', 'Ⅸ', 'Ⅹ', 'Ⅺ', 'Ⅻ'];
  const KW_A = ['기간', '구성', '내용', '대상', '목적', '방식', '방법', '일시', '일정', '주체', '장소', '참석'];
  const KW_B = ['심사기준', '심사 기준', '심사방법', '심사 방법', '심사항목', '심사 항목', '시상규모', '시상 규모', '신청절차', '신청 절차', '응모자격', '응모 자격', '응모분야', '응모 분야', '주요내용', '조사대상', '조사내용', '조사기간', '제출방법', '제출 방법', '참석대상', '평가항목', '활동기간', '활동내용', '활동방법'];
  const M = {
    제목: (t) => [P('표만들기', [165], [12]), P('표테두리타입', 1, 1, 1, 1), P('표테두리굵기', 6, 8, 6, 8), P('표배경색', 223, 230, 247), P('문장풀', '맑은 고딕', 20, 1, 1, t), P('표나가기')],
    참고: (n, t) => [P('표만들기', [22, 0.7, 137], [9]), P('셀여백제로'), P('표배경색', 223, 230, 247), P('폰트', '맑은 고딕'), P('글자크기', 17), P('진하게'), P('가운데정렬'), P('문장', '참고' + n), P('표오른쪽', 1), P('표테두리타입', 0, 0, 1, 1), P('표오른쪽', 1), P('폰트', '맑은 고딕'), P('글자크기', 17), P('진하게'), P('문장', ' ' + t), P('표나가기')],
    소제목: (n, t, w) => [P('기본정렬'), P('표만들기', [8, 1, w], [9]), P('셀여백제로'), P('표테두리색', 0, 51, 102), P('표배경색', 0, 51, 102), P('표테두리굵기', 8, 8, 8, 8), P('폰트', '맑은 고딕'), P('글자크기', 18), ['RUN', 'CharShapeBold'], ['RUN', 'ParagraphShapeAlignCenter'], P('글자색', 255, 255, 255), P('문장', n), ['RUN', 'TableRightCellAppend'], P('표테두리타입', 0, 0, 1, 0), ['RUN', 'TableRightCellAppend'], P('표테두리타입', 0, 1, 0, 0), P('표테두리굵기', 0, 8, 0, 0), P('표테두리색', 49, 95, 151), P('문장풀', '맑은 고딕', 18.1, 1, 0, t), P('표나가기2')],
    상단박스: (t) => [P('표만들기', [165], [25]), P('표테두리타입', 1, 1, 1, 1), P('표테두리굵기', 8, 8, 8, 8), P('표테두리색', 51, 51, 153), P('글자크기', 16), P('폰트', 'HY헤드라인M'), P('문단여백', 5, 5), P('문장', t), ['RUN', 'MoveRight'], ['RUN', 'BreakPara'], ['RUN', 'ParagraphShapeAlignJustify']],
  };
  function parseMarkdown(text) {
    return String(text).split(/\r\n|\n|\r/).map(s => {
      const i = s.indexOf(':'); if (i < 0) return ['엔터', '엔터'];
      const kw = s.slice(0, i).replace(/[^가-힣0-9\s]/g, '').trim();
      return [kw, s.slice(i + 1).trim()];
    });
  }
  function markdownOps(text) {
    const ops = []; const add = (...x) => x.forEach(o => ops.push(o));
    const items = parseMarkdown(text);
    let 참고 = 0, 소 = 0, 로마 = 0, 표 = 0, 시간 = 0, 심사 = 0, 표개수 = 0;
    const leave = () => add(['MOVEPOS', 105], ['MOVEPOS', 107], ['MOVEPOS', 23], P('표나가기'));
    const body = (indent, before, prefix, t, extra) => { add(...RESET, P('내어쓰기', indent), P('휴먼명조'), P('글자크기', 15), P('문단위', before)); if (extra) add(...extra); add(P('문장', prefix + t), P('엔터', 1)); };
    const label = (indent, lab, t) => {
      add(...RESET, P('내어쓰기', indent), P('휴먼명조'), P('글자크기', 15), P('문단위', 3), P('진하게'), P('문장', lab));
      if (t !== '') add(P('문장', ': '), P('기본글자'), P('글자간격', -8), P('문장', t));
      add(P('엔터', 1));
    };
    const sw = (t) => 4 + 6.2 * t.length - 2.9 * (t.split(' ').length - 1);
    for (const [k, v] of items) {
      if (k !== '표' && 표) { leave(); 표 = 0; }
      if (k !== '시간계획표' && 시간) { leave(); 시간 = 0; }
      if (k !== '심사기준표' && 심사) { leave(); 심사 = 0; }
      if (k === '소제목' || k === '숫자소제목' || k === '소제목숫자') { 소++; add(...M.소제목(String(소), ' ' + v, sw(v))); }
      else if (k === '소제목로마' || k === '로마소제목') { 로마 = Math.min(12, 로마 + 1); add(...M.소제목(ROMAN[로마], ' ' + v, sw(v))); }
      else if (k === '제목') add(...M.제목(v));
      else if (k === '참고') { 참고++; add(['RUN', 'BreakPage'], ...M.참고(String(참고), v)); }
      else if (k === '상단박스' || k === '서론' || k === '배경') add(...M.상단박스(v));
      else if (k === '동그라미' || k === '원') body(-30, 3, ' ○ ', v);
      else if (/^원(10|[1-9])$/.test(k)) body(-23.2, 3, String.fromCharCode(9311 + Number(k.slice(1))) + ' ', v, [P('진하게')]);
      else if (KW_A.includes(k)) label(-72.7, ' ○ ' + k, v);
      else if (KW_B.includes(k)) label(-30, ' ○ ' + k.slice(0, 2) + k.slice(-2), v);
      else if (k === '심사위원명단' || k === '심사위원 명단') { add(...RESET, P('내어쓰기', -30), P('휴먼명조'), P('글자크기', 15), P('문단위', 3), P('진하게'), P('문장', ' ○ 심사위원 명단:'), P('기본글자'), P('문장', ' ' + v), P('엔터', 1)); }
      else if (k === '일시방식' || k === '일시장소') { add(...RESET, P('내어쓰기', -30), P('휴먼명조'), P('글자크기', 15), P('문단위', 3), P('진하게'), P('문장', k === '일시방식' ? ' ○ 일시/방식:' : ' ○ 일시/장소:'), P('기본글자'), P('글자간격', -8), P('문장', ' ' + v), P('엔터', 1)); }
      else if (k === '바') body(-34.9, 5, '   - ', v);
      else if (k === '네모' || k === '사각형') { add(...RESET, P('내어쓰기', 0), P('진하게'), P('폰트', '맑은 고딕'), P('글자크기', 16), P('문단위', 10), P('문장', '□ ' + v), P('엔터', 1)); }
      else if (k === '당구' || k === '당구장') { add(...RESET, P('내어쓰기', -39.6), P('폰트', '맑은 고딕'), P('글자크기', 12), P('문단위', 0), P('문장', '    ※ ' + v), ['RUN', 'BreakPara']); }
      else if (k === '주석' || k === '주석1' || k === '별') { add(...RESET, P('내어쓰기', -41.1), P('폰트', '맑은 고딕'), P('글자크기', 12), P('문단위', 0), P('문장', '     * ' + v), ['RUN', 'BreakPara']); }
      else if (k === '주석2') { add(...RESET, P('내어쓰기', -41.1), P('폰트', '맑은 고딕'), P('글자크기', 12), P('문단위', 0), P('문장', '    ** ' + v), ['RUN', 'BreakPara']); }
      else if (k === '엔터') add(['RUN', 'BreakPara']);
      else if (k === '표' && v) {
        const cells = v.split(':');
        if (!표) {
          표 = 1; 표개수 = cells.length;
          let base = Math.max(100, 207 - 표개수 * 3.5);
          if (표개수 === 1) base = 130; if (표개수 === 2) base = 150; if (표개수 === 3) base = 170;
          const total = base - 40;
          const w = cells.map(c => { const s = c.replace(/ /g, ''); if (['순번', '번호', '구분'].some(x => s.includes(x))) return 1; if (s.includes('주민번호')) return 3; if (['주소', '내용', '사항', '세부'].some(x => s.includes(x))) return 4; return 2; });
          const sum = w.reduce((a, b) => a + b, 0);
          add(['RUN', 'ParagraphShapeAlignCenter'], P('표만들기', w.map(x => x / sum * total), [7.4, 7.4]), P('표전체'), P('글자크기', 12), P('폰트', '맑은 고딕'), P('표테두리굵기', 6, 6, 6, 6), ['RUN', 'ParagraphShapeAlignCenter'], ['RUN', 'Cancel'], ['MOVEPOS', 106], ['MOVEPOS', 104]);
          cells.forEach((c, i) => { add(P('진하게'), P('표배경색', 223, 230, 247), P('문장', c.trim())); if (i !== 표개수 - 1) add(P('표오른쪽', 1)); });
          add(P('기본글자'));
        } else {
          while (cells.length < 표개수) cells.push('');
          add(P('표오른쪽', 1));
          for (let i = 0; i < 표개수; i++) { add(P('문장', (cells[i] || '').trim())); if (i !== 표개수 - 1) add(P('표오른쪽', 1)); }
        }
      }
      else if (k === '시간계획표' && v) {
        const c = v.split(':'); while (c.length < 7) c.push('');
        if (!시간) {
          시간 = 1;
          add(P('표만들기', [27, 10, 88, 29], [11, 9]), P('표전체'), P('폰트', '맑은 고딕'), P('글자크기', 13), P('가운데정렬'), P('표내부선타입', 3, 3), P('표테두리굵기', 6, 6, 0, 0), P('표테두리타입', 1, 1, 0, 0), P('캔슬'), P('표처음'),
            P('셀선택'), P('표오른쪽', 1), P('셀병합'), P('진하게'), P('문장', '시 간'), P('표배경색', 223, 230, 247), P('표단일선', '하', 6, 8), P('표오른쪽', 1),
            P('기본글자'), P('진하게'), P('문장', '주요 내용'), P('표배경색', 223, 230, 247), P('표단일선', '하', 6, 8), P('표오른쪽', 1),
            P('진하게'), P('문장', '비 고'), P('표배경색', 223, 230, 247), P('표단일선', '하', 6, 8), P('표오른쪽', 1), P('기본글자'));
        } else add(P('표오른쪽', 1), P('기본글자'));
        add(P('문장', `${c[0].trim()}:${c[1].trim()}~${c[2].trim()}:${c[3].trim()}`), P('표오른쪽', 1), P('문장', c[4].trim()), P('표오른쪽', 1),
          P('기본글자'), P('진하게'), P('내어쓰기', -9.3), P('문장', '· ' + c[5].trim()), P('표오른쪽', 1), P('기본글자'), P('문장', c[6].trim()));
      }
      else if (k === '심사기준표' && v) {
        const c = v.split(':'); while (c.length < 4) c.push('');
        if (!심사) {
          심사 = 1;
          add(P('표만들기', [28, 120, 10], [5, 10]), P('표전체'), P('폰트', '맑은 고딕'), P('글자크기', 11), P('표내부선타입', 3, 3), P('표테두리굵기', 6, 6, 0, 0), P('표테두리타입', 1, 1, 0, 0), P('진하게'), P('줄간격', 110), P('캔슬'), P('표처음'),
            P('가운데정렬'), P('문장', '구분'), P('표배경색', 223, 230, 247), P('표단일선', '하', 6, 8), P('표오른쪽', 1),
            P('가운데정렬'), P('문장', '주요 내용'), P('표배경색', 223, 230, 247), P('표단일선', '하', 6, 8), P('표오른쪽', 1),
            P('가운데정렬'), P('문장', '배점'), P('표배경색', 223, 230, 247), P('표단일선', '하', 6, 8), P('표오른쪽', 1));
        } else add(P('표오른쪽', 1));
        add(P('문장', c[0].trim()), P('표오른쪽', 1), P('기본글자'), P('문장', '• ' + c[1].trim()), P('엔터', 1), P('문장', '• ' + c[2].trim()), P('표오른쪽', 1), P('가운데정렬'), P('문장', c[3].trim()));
      }
    }
    if (표 || 시간 || 심사) leave();
    return ops;
  }

  // ---------- OOXML 출력 ----------
  const esc = (s) => String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
  const hex = (c) => c ? c.map(x => Math.max(0, Math.min(255, x | 0)).toString(16).padStart(2, '0')).join('').toUpperCase() : 'auto';

  class Writer {
    constructor(opts) {
      this.o = Object.assign({ fontMap: DEFAULT_FONT_MAP, mapFonts: true, scale: 1, cellLine: 1 }, opts || {});
    }
    font(name) {
      let f = name, bold = false;
      if (this.o.mapFonts && this.o.fontMap[name]) { const m = this.o.fontMap[name].split('|'); f = m[0]; bold = m[1] === 'b'; }
      return { f, bold };
    }
    rPr(rp) {
      const { f, bold } = this.font(rp.font);
      let x = `<w:rFonts w:ascii="${esc(f)}" w:hAnsi="${esc(f)}" w:eastAsia="${esc(f)}" w:cs="${esc(f)}"/>`;
      if (rp.bold || bold) x += '<w:b/><w:bCs/>';
      if (rp.italic) x += '<w:i/>';
      if (rp.strike) x += '<w:strike/>';
      if (rp.color) x += `<w:color w:val="${hex(rp.color)}"/>`;
      const hp = Math.max(2, Math.round(rp.size * 2));
      if (rp.spacing) x += `<w:spacing w:val="${Math.round(rp.size * 20 * rp.spacing / 100)}"/>`;
      if (rp.ratio && rp.ratio !== 100) x += `<w:w w:val="${Math.max(1, Math.min(600, Math.round(rp.ratio)))}"/>`;
      x += `<w:sz w:val="${hp}"/><w:szCs w:val="${hp}"/>`;
      if (rp.shade) x += `<w:shd w:val="clear" w:color="auto" w:fill="${hex(rp.shade)}"/>`;
      if (rp.underline) x += '<w:u w:val="single"/>';
      if (rp.sup) x += '<w:vertAlign w:val="superscript"/>';
      return `<w:rPr>${x}</w:rPr>`;
    }
    pPr(p, inCell) {
      const pp = p.pp; let x = '';
      if (pp.tabs) x += '<w:tabs>' + pp.tabs.map(t => `<w:tab w:val="${t.align || 'left'}" w:leader="${t.leader || 'none'}" w:pos="${t.pos}"/>`).join('') + '</w:tabs>';
      if (pp.shade) x += `<w:shd w:val="clear" w:color="auto" w:fill="${hex(pp.shade)}"/>`;
      x += '<w:snapToGrid w:val="0"/>';
      let line = Math.max(1, Math.round(240 * (pp.line || 160) / 100 / 1.25));
      // 표 칸 안: 한글보다 Word가 줄 아래 여백을 크게 잡아서, 기본은 1줄 간격으로 줄인다
      if (inCell && this.o.cellLine) line = Math.min(line, Math.round(240 * this.o.cellLine));
      x += `<w:spacing w:before="${Math.round((pp.before || 0) * 20)}" w:after="${Math.round((pp.after || 0) * 20)}" w:line="${line}" w:lineRule="auto"/>`;
      const L = Math.round((pp.left || 0) * 20), R = Math.round((pp.right || 0) * 20), I = Math.round((pp.indent || 0) * 20);
      if (I < 0) x += `<w:ind w:left="${L - I}" w:right="${R}" w:hanging="${-I}"/>`;
      else x += `<w:ind w:left="${L}" w:right="${R}" w:firstLine="${I}"/>`;
      x += '<w:contextualSpacing w:val="0"/>';
      const jc = { both: 'both', center: 'center', right: 'right', left: 'left', distribute: 'distribute' }[pp.align] || 'both';
      x += `<w:jc w:val="${jc}"/>`;
      const markRp = p.runs.length ? p.runs[p.runs.length - 1].rp : p.mark;
      x += this.rPr(markRp);
      return `<w:pPr>${x}</w:pPr>`;
    }
    run(r) {
      if (r.br === 'page') return '<w:r><w:br w:type="page"/></w:r>';
      if (r.field) {
        const big = Object.assign({}, r.rp, { size: Math.round(r.rp.size * 1.4) });
        return `<w:r>${this.rPr(r.rp)}<w:fldChar w:fldCharType="begin"/></w:r><w:r>${this.rPr(r.rp)}<w:instrText xml:space="preserve"> EQ \\o\\ac(</w:instrText></w:r><w:r>${this.rPr(big)}<w:instrText>○</w:instrText></w:r><w:r>${this.rPr(r.rp)}<w:instrText xml:space="preserve">,${esc(r.text)})</w:instrText></w:r><w:r>${this.rPr(r.rp)}<w:fldChar w:fldCharType="end"/></w:r>`;
      }
      const parts = String(r.text).split('\t');
      let inner = '';
      parts.forEach((s, i) => { if (i) inner += '<w:tab/>'; if (s) inner += `<w:t xml:space="preserve">${esc(s)}</w:t>`; });
      return `<w:r>${this.rPr(r.rp)}${inner}</w:r>`;
    }
    para(p, inCell) {
      // 같은 서식의 연속 run 합치기
      const runs = [];
      for (const r of p.runs) {
        const last = runs[runs.length - 1];
        if (last && !last.br && !r.br && !last.field && !r.field && JSON.stringify(last.rp) === JSON.stringify(r.rp)) last.text += r.text; else runs.push(Object.assign({}, r));
      }
      return `<w:p>${this.pPr(p, inCell)}${runs.map(r => this.run(r)).join('')}</w:p>`;
    }
    edge(tag, e) {
      if (!e || !e.t) return `<w:${tag} w:val="nil"/>`;
      const sz = Math.max(2, Math.min(96, Math.round(BW_MM[Math.max(0, Math.min(15, e.w | 0))] / 25.4 * 72 * 8)));
      return `<w:${tag} w:val="${BTYPE[e.t] || 'single'}" w:sz="${sz}" w:space="0" w:color="${hex(e.c || [0, 0, 0])}"/>`;
    }
    table(t) {
      const sc = this.o.scale || 1;
      const tw = t.cols.map(w => Math.max(1, Math.round(w * MM2TW * sc)));
      const total = tw.reduce((a, b) => a + b, 0);
      const jc = t.align === 'center' ? 'center' : t.align === 'right' ? 'right' : 'left';
      const dm = t.defMar || [0.5, 0.5, 1.0, 1.0];
      let x = `<w:tbl><w:tblPr><w:tblW w:w="${total}" w:type="dxa"/><w:jc w:val="${jc}"/>`;
      x += `<w:tblLayout w:type="fixed"/><w:tblCellMar><w:top w:w="${Math.round(dm[0] * MM2TW)}" w:type="dxa"/><w:left w:w="${Math.round(dm[2] * MM2TW)}" w:type="dxa"/><w:bottom w:w="${Math.round(dm[1] * MM2TW)}" w:type="dxa"/><w:right w:w="${Math.round(dm[3] * MM2TW)}" w:type="dxa"/></w:tblCellMar>`;
      x += '<w:tblLook w:val="0000" w:firstRow="0" w:lastRow="0" w:firstColumn="0" w:lastColumn="0" w:noHBand="1" w:noVBand="1"/></w:tblPr>';
      x += '<w:tblGrid>' + tw.map(w => `<w:gridCol w:w="${w}"/>`).join('') + '</w:tblGrid>';
      for (let r = 0; r < t.R; r++) {
        const hTw = Math.max(1, Math.round(t.h[r] * MM2TW * sc));
        x += `<w:tr><w:trPr><w:trHeight w:val="${hTw}" w:hRule="atLeast"/>${t.headerRow && r === 0 ? '<w:tblHeader/>' : ''}</w:trPr>`;
        for (let c = 0; c < t.C;) {
          const k = t.grid[r][c];
          const cs = k.cs;
          const w = tw.slice(k.c, k.c + cs).reduce((a, b) => a + b, 0);
          let pr = `<w:tcW w:w="${w}" w:type="dxa"/>`;
          if (cs > 1) pr += `<w:gridSpan w:val="${cs}"/>`;
          if (k.rs > 1) pr += k.r === r ? '<w:vMerge w:val="restart"/>' : '<w:vMerge/>';
          const R1 = k.r + k.rs - 1;
          pr += '<w:tcBorders>' + this.edge('top', t.hE[k.r][k.c]) + this.edge('left', t.vE[r][k.c]) +
            this.edge('bottom', t.hE[R1 + 1][k.c]) + this.edge('right', t.vE[r][k.c + cs]);
          if (k.diag) pr += this.edge(k.diag.dir, { t: 1, w: k.diag.w || 1, c: [0, 0, 0] });
          pr += '</w:tcBorders>';
          if (k.fill) pr += `<w:shd w:val="clear" w:color="auto" w:fill="${hex(k.fill)}"/>`;
          if (k.mar) pr += `<w:tcMar><w:top w:w="${Math.round(k.mar[0] * MM2TW)}" w:type="dxa"/><w:left w:w="${Math.round(k.mar[2] * MM2TW)}" w:type="dxa"/><w:bottom w:w="${Math.round(k.mar[1] * MM2TW)}" w:type="dxa"/><w:right w:w="${Math.round(k.mar[3] * MM2TW)}" w:type="dxa"/></w:tcMar>`;
          pr += `<w:vAlign w:val="${k.va || 'center'}"/>`;
          let body;
          if (k.r === r) body = this.blocks(k.cont.blocks, true);
          else body = `<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/><w:rPr><w:sz w:val="2"/></w:rPr></w:pPr></w:p>`;
          x += `<w:tc><w:tcPr>${pr}</w:tcPr>${body}</w:tc>`;
          c += cs;
        }
        x += '</w:tr>';
      }
      return x + '</w:tbl>';
    }
    blocks(blocks, inCell) {
      let x = '';
      blocks.forEach((b, i) => {
        x += b.kind === 'p' ? this.para(b, inCell) : this.table(b);
        // 표 다음에 문단이 없으면 작은 빈 문단(표가 붙어 버리지 않도록)
        if (b.kind === 't' && (i === blocks.length - 1 || blocks[i + 1].kind === 't')) {
          const hp = b.hostPP || DEF_PP; const sz = inCell ? 2 : 2;
          x += `<w:p><w:pPr><w:snapToGrid w:val="0"/><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/><w:rPr><w:sz w:val="${sz}"/><w:szCs w:val="${sz}"/></w:rPr></w:pPr></w:p>`;
        }
      });
      if (!blocks.length) x = '<w:p/>';
      return x;
    }
  }

  // 문서 끝의 불필요한 빈 문단 제거(커서 위치용 빈 줄 1개는 남김)
  function trimBody(blocks) {
    while (blocks.length > 2 && blocks[blocks.length - 1].kind === 'p' && blocks[blocks.length - 1].isEmpty() &&
      blocks[blocks.length - 2].kind === 'p' && blocks[blocks.length - 2].isEmpty()) blocks.pop();
    if (blocks.length > 1 && blocks[0].kind === 'p' && blocks[0].isEmpty()) blocks.shift();
    return blocks;
  }

  const W_NS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';

  function render(ops, opts) {
    const em = new Emulator(opts).run(ops);
    const w = new Writer(opts);
    const body = w.blocks(trimBody(em.body.blocks), false);
    const header = em.header ? w.blocks(em.header.blocks, false) : null;
    const footer = em.footer ? w.blocks(em.footer.blocks, false) : null;
    return { body, header, footer, pageSetup: em.pageSetup, pageNumber: em.pageNumber, warnings: [...em.warn] };
  }

  // Office.js insertOoxml용 패키지
  function pkg(bodyXml) {
    return `<pkg:package xmlns:pkg="http://schemas.microsoft.com/office/2006/xmlPackage">` +
      `<pkg:part pkg:name="/_rels/.rels" pkg:contentType="application/vnd.openxmlformats-package.relationships+xml"><pkg:xmlData>` +
      `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>` +
      `</pkg:xmlData></pkg:part>` +
      `<pkg:part pkg:name="/word/document.xml" pkg:contentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"><pkg:xmlData>` +
      `<w:document ${W_NS}><w:body>${bodyXml}</w:body></w:document></pkg:xmlData></pkg:part></pkg:package>`;
  }

  return { Emulator, Writer, render, pkg, DEFAULT_FONT_MAP, W_NS, esc, markdownOps, parseMarkdown };
});
