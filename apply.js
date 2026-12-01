/* 을피스 for Word — Word 문서에 적용하는 부분 (Office.js)
 * 1) 양식 넣기: 엔진이 만든 OOXML을 커서 위치에 넣기
 * 2) 서식 버튼: 을피스의 글자·문단·표 서식 명령을 선택 영역에 적용
 * 3) 도구: 금액 한글화, 쉼표, 정렬, 날짜 변환 같은 선택 영역 가공
 */
/* global Word, EulfficeEngine */
(function (root) {
  'use strict';
  const E = root.EulfficeEngine;
  const S = root.EulfficeSettings = root.EulfficeSettings || { mapFonts: true, scale: 1, cellLine: 1 };

  const hex2 = (c) => '#' + c.map(x => Math.max(0, Math.min(255, x | 0)).toString(16).padStart(2, '0')).join('').toUpperCase();
  function mapFont(name) {
    if (!S.mapFonts) return { f: name, bold: false };
    const m = (E.DEFAULT_FONT_MAP[name] || name).split('|');
    return { f: m[0], bold: m[1] === 'b' };
  }

  // ---------- 1) 양식 넣기 ----------
  async function insertOps(ops) {
    const out = E.render(ops, { mapFonts: S.mapFonts, scale: S.scale, cellLine: S.cellLine });
    await Word.run(async (ctx) => {
      let sel = ctx.document.getSelection();
      sel.load('isEmpty');
      await ctx.sync();
      if (!sel.isEmpty) sel = sel.getRange('End');
      const r = sel.insertOoxml(E.pkg(out.body), 'Replace');
      if (out.header || out.footer || out.pageNumber) {
        const sec = ctx.document.sections.getFirst();
        if (out.header) sec.getHeader('Primary').insertOoxml(E.pkg(out.header), 'Replace');
        if (out.footer) sec.getFooter('Primary').insertOoxml(E.pkg(out.footer), 'Replace');
        if (out.pageNumber) {
          const fld = '<w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:t xml:space="preserve">- </w:t></w:r><w:fldSimple w:instr=" PAGE "><w:r><w:t>1</w:t></w:r></w:fldSimple><w:r><w:t xml:space="preserve"> -</w:t></w:r></w:p>';
          sec.getFooter('Primary').insertOoxml(E.pkg(fld), 'Replace');
        }
      }
      r.select('End');
      await ctx.sync();
    });
    return out;
  }

  // ---------- 2) 서식 버튼 ----------
  const CHAR = new Set(['폰트', '글자크기', '글자색', '진하게', '기본글자', '글자음영', '밑줄', '이탤릭', '윗첨자', '휴먼명조', '중고딕', '신명조', '견고딕', '견명조', '신명태고딕', '신명중명조', '타임즈뉴로만']);
  const FONT_FN = { 휴먼명조: '휴먼명조', 중고딕: '한양중고딕', 신명조: '한양신명조', 견고딕: 'HY견고딕', 견명조: 'HY견명조', 신명태고딕: '신명 태고딕', 신명중명조: '신명 중명조', 타임즈뉴로만: 'Times New Roman' };
  const PARA = new Set(['가운데정렬', '기본정렬', '오른쪽정렬', '왼쪽정렬', '배분정렬', '줄간격', '문단위', '문단아래', '내어쓰기', '문단여백']);
  const RUNCHAR = { CharShapeBold: 1, CharShapeNormal: 1, CharShapeUnderline: 1, CharShapeItalic: 1, CharShapeSuperscript: 1 };
  const RUNPARA = { ParagraphShapeAlignCenter: 'Centered', ParagraphShapeAlignJustify: 'Justified', ParagraphShapeAlignRight: 'Right', ParagraphShapeAlignLeft: 'Left', ParagraphShapeAlignDistribute: 'Justified' };
  const BT = ['None', 'Single', 'Dashed', 'Dotted', 'DotDashed', 'Dot2Dashed', 'Dashed', 'Dotted', 'Double', 'ThinThickSmall', 'ThickThinSmall', 'ThinThickThinSmall', 'Wave', 'DoubleWave', 'ThreeDEngrave', 'ThreeDEmboss', 'Single', 'Single'];
  const BW_MM = [0.1, 0.12, 0.15, 0.2, 0.25, 0.3, 0.4, 0.5, 0.6, 0.7, 1.0, 1.5, 2.0, 3.0, 4.0, 5.0];
  const WORD_W = [0.25, 0.5, 0.75, 1, 1.5, 2.25, 3, 4.5, 6];
  const ptOf = (i) => { const p = BW_MM[Math.max(0, Math.min(15, i | 0))] * 72 / 25.4; return WORD_W.reduce((a, b) => Math.abs(b - p) < Math.abs(a - p) ? b : a); };

  async function selectedCells(ctx) {
    const sel = ctx.document.getSelection();
    const t = sel.parentTableOrNullObject; t.load('isNullObject');
    await ctx.sync();
    if (t.isNullObject) return null;
    t.rows.load('items');
    await ctx.sync();
    t.rows.items.forEach(r => r.cells.load('items/rowIndex,items/cellIndex'));
    await ctx.sync();
    const all = []; t.rows.items.forEach(r => r.cells.items.forEach(c => all.push(c)));
    const cmp = all.map(c => c.body.getRange('Whole').compareLocationWith(sel));
    await ctx.sync();
    const picked = all.filter((c, i) => ['Inside', 'Equal', 'Contains', 'OverlapsBefore', 'OverlapsAfter'].includes(cmp[i].value));
    return { table: t, all, picked: picked.length ? picked : [] };
  }

  async function applyFormat(ops) {
    let charOps = [], paraOps = [], tblOps = [], whole = false;
    for (const o of ops) {
      const [k, n] = o;
      if (k === 'RUN' && RUNCHAR[n]) charOps.push(o);
      else if (k === 'RUN' && RUNPARA[n]) paraOps.push(o);
      else if (k === 'RUN' && /^Paragraph.*LineSpacing/.test(n)) paraOps.push(o);
      else if (k === 'RUN' && /^Table/.test(n)) { if (/Block/.test(n)) { if (n === 'TableCellBlockExtend') whole = whole || 0.5; } else tblOps.push(o); }
      else if (k === 'P' && CHAR.has(n)) charOps.push(o);
      else if (k === 'P' && PARA.has(n)) paraOps.push(o);
      else if (k === 'P' && (n === '표전체' || n === '셀전체')) whole = true;
      else if (k === 'P' && /^(표|셀세로)/.test(n)) tblOps.push(o);
    }
    if (!whole) whole = tblOps.some(o => o[1] === '표내부선타입' || o[1] === '표내부선굵기');
    await Word.run(async (ctx) => {
      const sel = ctx.document.getSelection();
      if (charOps.length) {
        sel.font.load('bold,italic,underline,superscript,size');
        await ctx.sync();
        const st = { bold: sel.font.bold === true, italic: sel.font.italic === true, underline: sel.font.underline && sel.font.underline !== 'None', sup: sel.font.superscript === true };
        const set = {};
        for (const [k, n, ...a] of charOps) {
          if (n === '폰트' || FONT_FN[n]) { const m = mapFont(n === '폰트' ? a[0] : FONT_FN[n]); set.name = m.f; if (m.bold) set.bold = st.bold = true; }
          else if (n === '글자크기') set.size = a[0];
          else if (n === '글자색') set.color = hex2(a);
          else if (n === '진하게') { set.bold = st.bold = true; set.italic = st.italic = false; set.underline = 'None'; st.underline = false; }
          else if (n === '기본글자' || n === 'CharShapeNormal') { set.bold = st.bold = false; set.italic = st.italic = false; set.underline = 'None'; st.underline = false; set.superscript = st.sup = false; }
          else if (n === 'CharShapeBold') set.bold = st.bold = !st.bold;
          else if (n === 'CharShapeItalic' || n === '이탤릭') set.italic = st.italic = !st.italic;
          else if (n === 'CharShapeUnderline' || n === '밑줄') { st.underline = !st.underline; set.underline = st.underline ? 'Single' : 'None'; }
          else if (n === 'CharShapeSuperscript' || n === '윗첨자') set.superscript = st.sup = !st.sup;
          else if (n === '글자음영') set.highlightColor = (a[0] >= 0xFFFFFFFF || a[0] < 0) ? null : hex2([a[0] & 255, (a[0] >> 8) & 255, (a[0] >> 16) & 255]);
        }
        Object.entries(set).forEach(([k, v]) => { sel.font[k] = v; });
      }
      if (paraOps.length) {
        const ps = sel.paragraphs; ps.load('items/lineSpacing,items/leftIndent,items/firstLineIndent');
        sel.font.load('size');
        await ctx.sync();
        const size = sel.font.size || 12;
        for (const p of ps.items) {
          for (const [k, n, ...a] of paraOps) {
            if (k === 'RUN' && RUNPARA[n]) p.alignment = RUNPARA[n];
            else if (n === 'ParagraphShapeIncreaseLineSpacing') p.lineSpacing = (p.lineSpacing || size * 1.2) + 1.2;
            else if (n === 'ParagraphShapeDecreaseLineSpacing') p.lineSpacing = Math.max(size * 0.6, (p.lineSpacing || size * 1.2) - 1.2);
            else if (n === '가운데정렬') p.alignment = 'Centered';
            else if (n === '기본정렬' || n === '배분정렬') p.alignment = 'Justified';
            else if (n === '오른쪽정렬') p.alignment = 'Right';
            else if (n === '왼쪽정렬') p.alignment = 'Left';
            else if (n === '줄간격') p.lineSpacing = 12 * a[0] / 100 / 1.25;
            else if (n === '문단위') p.spaceBefore = a[0];
            else if (n === '문단아래') p.spaceAfter = a[0];
            else if (n === '내어쓰기') { if (a[0] < 0) { p.leftIndent = -a[0]; p.firstLineIndent = a[0]; } else { p.leftIndent = 0; p.firstLineIndent = a[0]; } }
            else if (n === '문단여백') { p.rightIndent = a[1]; }
          }
        }
      }
      if (tblOps.length) {
        const s = await selectedCells(ctx);
        if (!s) throw new Error('표 안에 커서를 두거나 칸을 선택한 뒤 눌러 주세요.');
        let cells = s.picked;
        if (whole === true || cells.length <= 1 && whole) cells = s.all;
        const R0 = Math.min(...cells.map(c => c.rowIndex)), R1 = Math.max(...cells.map(c => c.rowIndex));
        const C0 = Math.min(...cells.map(c => c.cellIndex)), C1 = Math.max(...cells.map(c => c.cellIndex));
        const plan = new Map(); // cell -> {Top:{}, ...}
        const side = (c, loc, fn) => { if (!plan.has(c)) plan.set(c, {}); const p = plan.get(c); p[loc] = p[loc] || {}; fn(p[loc]); };
        const outer = (loc, fn) => cells.forEach(c => {
          if (loc === 'Top' && c.rowIndex === R0) side(c, 'Top', fn);
          if (loc === 'Bottom' && c.rowIndex === R1) side(c, 'Bottom', fn);
          if (loc === 'Left' && c.cellIndex === C0) side(c, 'Left', fn);
          if (loc === 'Right' && c.cellIndex === C1) side(c, 'Right', fn);
        });
        const inner = (dir, fn) => cells.forEach(c => {
          if (dir === 'h') { if (c.rowIndex > R0) side(c, 'Top', fn); if (c.rowIndex < R1) side(c, 'Bottom', fn); }
          else { if (c.cellIndex > C0) side(c, 'Left', fn); if (c.cellIndex < C1) side(c, 'Right', fn); }
        });
        const LOC = ['Top', 'Bottom', 'Left', 'Right'];
        const SIDE = { 상: 'Top', 하: 'Bottom', 좌: 'Left', 우: 'Right' };
        const tasks = [];
        for (const [k, n, ...a] of tblOps) {
          if (n === '표테두리타입') LOC.forEach((l, i) => a[i] != null && outer(l, e => e.type = BT[a[i]] || 'Single'));
          else if (n === '표테두리굵기') LOC.forEach((l, i) => a[i] != null && outer(l, e => e.width = ptOf(a[i])));
          else if (n === '표테두리색') LOC.forEach(l => outer(l, e => e.color = hex2(a)));
          else if (n === '표테두리단일선' || n === '표단일선') { const l = SIDE[a[0]]; if (l) outer(l, e => { e.width = ptOf(a[1]); e.type = BT[a[2]] || 'Single'; }); }
          else if (n === '표테두리단일선색') { const l = SIDE[a[0]]; if (l) outer(l, e => e.color = hex2(a.slice(1))); }
          else if (n === '표내부선타입') { inner('h', e => e.type = BT[a[0]] || 'Single'); inner('v', e => e.type = BT[a[1]] || 'Single'); }
          else if (n === '표내부선굵기') { inner('h', e => e.width = ptOf(a[0])); inner('v', e => e.width = ptOf(a[1])); }
          else if (n === '표내부선색') { inner('h', e => e.color = hex2(a)); inner('v', e => e.color = hex2(a)); }
          else if (n === '표배경색') tasks.push(() => cells.forEach(c => { c.shadingColor = hex2(a); }));
          else if (n === '표배경제거') tasks.push(() => cells.forEach(c => { c.shadingColor = '#FFFFFF'; }));
          else if (n === '셀세로정렬') tasks.push(() => cells.forEach(c => { c.verticalAlignment = ['Top', 'Center', 'Bottom'][a[0]] || 'Center'; }));
          else if (n === 'TableInsertLowerRow') tasks.push(() => cells[cells.length - 1].parentRow.insertRows('After', 1));
          else if (n === 'TableInsertUpperRow') tasks.push(() => cells[0].parentRow.insertRows('Before', 1));
          else if (n === 'TableDeleteRow') tasks.push(() => cells[0].parentRow.delete());
          else if (n === 'TableInsertLeftColumn') tasks.push(() => cells[0].insertColumns('Before', 1));
          else if (n === 'TableInsertRightColumn') tasks.push(() => cells[cells.length - 1].insertColumns('After', 1));
          else if (n === 'TableDeleteColumn') tasks.push(() => cells[0].deleteColumn());
        }
        for (const [c, sides] of plan) for (const [loc, e] of Object.entries(sides)) {
          const b = c.getBorder(loc);
          if (e.type) b.type = e.type;
          if (e.type !== 'None') { if (e.width) b.width = e.width; if (e.color) b.color = e.color; if (!e.color && e.type) b.color = b.color || '#000000'; }
        }
        tasks.forEach(f => f());
      }
      await ctx.sync();
    });
  }

  // ---------- 3) 도구 ----------
  const NUM_KO = ['', '일', '이', '삼', '사', '오', '육', '칠', '팔', '구'];
  function koreanNumber(n) {
    n = Math.floor(Math.abs(n)); if (n === 0) return '영';
    const units = ['', '만', '억', '조', '경']; let out = '', i = 0;
    while (n > 0) {
      const part = n % 10000; n = Math.floor(n / 10000);
      if (part) {
        let s = ''; const d = [Math.floor(part / 1000), Math.floor(part / 100) % 10, Math.floor(part / 10) % 10, part % 10];
        ['천', '백', '십', ''].forEach((u, j) => { if (d[j]) s += NUM_KO[d[j]] + u; });
        out = s + units[i] + out;
      }
      i++;
    }
    return out;
  }
  const comma = (s) => s.replace(/\d+(\.\d+)?/g, (m) => { const [a, b] = m.split('.'); return a.replace(/\B(?=(\d{3})+(?!\d))/g, ',') + (b ? '.' + b : ''); });
  // 아주 작은 사칙연산 계산기(eval 없이)
  function calc(expr) {
    const t = String(expr).replace(/,/g, '').replace(/×/g, '*').replace(/÷/g, '/').match(/\d+(\.\d+)?|[()+\-*/]/g) || [];
    let i = 0;
    const peek = () => t[i], eat = () => t[i++];
    const prim = () => { const x = eat(); if (x === '(') { const v = sum(); eat(); return v; } if (x === '-') return -prim(); return parseFloat(x); };
    const prod = () => { let v = prim(); while (peek() === '*' || peek() === '/') { const o = eat(); const w = prim(); v = o === '*' ? v * w : v / w; } return v; };
    const sum = () => { let v = prod(); while (peek() === '+' || peek() === '-') { const o = eat(); const w = prod(); v = o === '+' ? v + w : v - w; } return v; };
    const v = sum(); if (!isFinite(v)) throw new Error('계산할 수 없는 식이에요.');
    return Math.round(v * 1e6) / 1e6;
  }
  const W = '일월화수목금토';
  function parseDate(s) {
    let m = s.match(/(\d{4})\s*[.\-/년]\s*(\d{1,2})\s*[.\-/월]\s*(\d{1,2})/) || s.match(/(\d{4})(\d{2})(\d{2})/);
    if (m) return new Date(+m[1], +m[2] - 1, +m[3]);
    m = s.match(/[‘'](\d{2})\.\s*(\d{1,2})\.\s*(\d{1,2})/); if (m) return new Date(2000 + +m[1], +m[2] - 1, +m[3]);
    return null;
  }
  function fmtDate(d, f) {
    const y = d.getFullYear(), m = d.getMonth() + 1, dd = d.getDate(), w = W[d.getDay()], p2 = (x) => String(x).padStart(2, '0');
    return ({
      '점요일': `${y}. ${m}. ${dd}.(${w})`, '점': `${y}. ${m}. ${dd}.`, '붙임점': `${y}.${m}.${dd}.`, '바': `${y}-${p2(m)}-${p2(dd)}`,
      '한글': `${y}년 ${m}월 ${dd}일`, '한글요일': `${y}년 ${m}월 ${dd}일(${w})`, '축약': `‘${String(y).slice(2)}. ${m}. ${dd}.`,
      '축약요일': `‘${String(y).slice(2)}. ${m}. ${dd}.(${w})`, '월일요일': `${m}. ${dd}.(${w})`, '슬래시': `${y}/${p2(m)}/${p2(dd)}`,
    })[f] || `${y}. ${m}. ${dd}.(${w})`;
  }
  function age(s) {
    let m = s.match(/(\d{2})(\d{2})(\d{2})\s*-\s*([1-4])/), b;
    if (m) b = new Date((m[4] <= '2' ? 1900 : 2000) + +m[1], +m[2] - 1, +m[3]);
    else b = parseDate(s);
    if (!b) return null;
    const now = new Date(); let a = now.getFullYear() - b.getFullYear();
    if (now.getMonth() < b.getMonth() || now.getMonth() === b.getMonth() && now.getDate() < b.getDate()) a--;
    return a;
  }
  const BULLET_RE = /^[\s 　]*([□■○●◦∘·•\-–※*◇◆▶▷☞①-⑳ⅠⅡⅢⅣⅤⅥⅦⅧⅨⅩ]+[.)]?[\s ]*)+/;

  async function withParas(fn) {
    return Word.run(async (ctx) => {
      const sel = ctx.document.getSelection(); sel.load('text,isEmpty');
      const ps = sel.paragraphs; ps.load('items/text');
      await ctx.sync();
      return fn(ctx, sel, ps.items);
    });
  }
  // 선택이 한 문단 안 일부면 그 부분만, 아니면 문단별로 바꿈
  async function transformText(fn) {
    return withParas(async (ctx, sel, ps) => {
      if (sel.isEmpty) throw new Error('먼저 바꿀 글을 선택해 주세요.');
      if (ps.length === 1 && sel.text.trim() !== ps[0].text.trim()) sel.insertText(fn(sel.text), 'Replace');
      else ps.forEach(p => { const t = fn(p.text); if (t !== p.text) p.insertText(t, 'Replace'); });
      await ctx.sync();
    });
  }

  const BULLETS = {
    네모: { prefix: '□ ', font: '맑은 고딕', size: 15, indent: 0, bold: true, before: 0, line: 140 },
    네모헤드: { prefix: '□ ', font: 'HY헤드라인M', size: 16, indent: 0, bold: false, before: 10, line: 160 },
    동그라미: { prefix: ' ○ ', font: '휴먼명조', size: 15, indent: -30, bold: false, before: 0, line: 140 },
    바: { prefix: '   - ', font: '휴먼명조', size: 15, indent: -37.4, bold: false, before: 0, line: 140 },
    당구장: { prefix: '    ※ ', font: '맑은 고딕', size: 12, indent: -39.6, bold: false, before: 0, line: 140 },
    별: { prefix: '     * ', font: '맑은 고딕', size: 12, indent: -41.1, bold: false, before: 0, line: 140 },
    쌍별: { prefix: '    ** ', font: '맑은 고딕', size: 12, indent: -40.2, bold: false, before: 0, line: 140 },
  };
  async function bullet(kind) {
    const b = BULLETS[kind];
    const fm = mapFont(b.font);
    return withParas(async (ctx, sel, ps) => {
      if (sel.isEmpty && ps.length === 1 && !ps[0].text.trim()) {
        // 빈 줄: 글머리와 서식을 넣고 커서를 뒤로
        const ops = [['P', '기본글자'], ['P', '폰트', b.font], ['P', '글자크기', b.size], ['P', '줄간격', b.line], ['P', '문단위', b.before], ['P', '내어쓰기', b.indent]];
        if (b.bold) ops.push(['P', '진하게']);
        ops.push(['P', '문장', b.prefix]);
        const out = E.render(ops, { mapFonts: S.mapFonts, scale: S.scale, cellLine: S.cellLine });
        const r = sel.insertOoxml(E.pkg(out.body), 'Replace'); r.select('End');
        await ctx.sync(); return;
      }
      ps.forEach(p => {
        const body = p.text.replace(BULLET_RE, '');
        p.insertText(b.prefix + body, 'Replace');
        p.font.name = fm.f; p.font.size = b.size; p.font.bold = b.bold || fm.bold;
        if (b.indent < 0) { p.leftIndent = -b.indent; p.firstLineIndent = b.indent; } else { p.leftIndent = 0; p.firstLineIndent = 0; }
        p.spaceBefore = b.before; p.spaceAfter = 0; p.lineSpacing = 12 * b.line / 100 / 1.25;
      });
      await ctx.sync();
    });
  }

  async function cellsTool(fn) {
    return Word.run(async (ctx) => {
      const s = await selectedCells(ctx);
      if (!s) throw new Error('표 안의 칸을 선택해 주세요.');
      const cells = s.picked.length ? s.picked : s.all;
      cells.forEach(c => c.load('value,rowIndex,cellIndex'));
      await ctx.sync();
      const res = fn(cells, s);
      await ctx.sync();
      return res;
    });
  }
  const num = (v) => { const m = String(v).replace(/,/g, '').match(/-?\d+(\.\d+)?/); return m ? parseFloat(m[0]) : null; };

  const TOOLS = {
    금액한글화: () => transformText(t => t.replace(/\d[\d,]*/g, (m) => { const n = Number(m.replace(/,/g, '')); return `금${comma(String(n))}원(금${koreanNumber(n)}원)`; })),
    쉼표넣기: () => transformText(comma),
    쉼표빼기: () => transformText(t => t.replace(/(\d),(?=\d{3})/g, '$1')),
    여백정리: () => transformText(t => t.replace(/[  　]{2,}/g, ' ').trim()),
    엔터정리: () => withParas(async (ctx, sel, ps) => { if (ps.length < 2) return; const s = ps.map(p => p.text.trim()).filter(Boolean).join(' '); sel.insertText(s, 'Replace'); await ctx.sync(); }),
    오름차순: () => sortParas((a, b) => a.localeCompare(b, 'ko', { numeric: true })),
    내림차순: () => sortParas((a, b) => b.localeCompare(a, 'ko', { numeric: true })),
    짧은차순: () => sortParas((a, b) => a.length - b.length),
    맨앞제거: () => transformText(t => t.slice(1)),
    맨뒤제거: () => transformText(t => t.slice(0, -1)),
    앞에붙이기: (s) => transformText(t => s + t),
    뒤에붙이기: (s) => transformText(t => t + s),
    바꾸기: (a, b) => Word.run(async (ctx) => {
      const sel = ctx.document.getSelection(); sel.load('isEmpty'); await ctx.sync();
      const scope = sel.isEmpty ? ctx.document.body : sel;
      const rs = scope.search(a, { matchCase: true }); rs.load('items'); await ctx.sync();
      rs.items.forEach(r => r.insertText(b, 'Replace')); await ctx.sync(); return rs.items.length + '곳을 바꿨어요.';
    }),
    형광노랑: () => hl('#FFFF00'), 형광주황: () => hl('#FFC000'), 형광초록: () => hl('#92D050'), 형광지우기: () => hl(null),
    만나이: () => transformText(t => { const a = age(t); return a == null ? t : `${t.trim()}(만 ${a}세)`; }),
    계산: () => transformText(t => { const v = calc(t.replace(/=.*$/, '')); return `${t.replace(/=.*$/, '').trim()} = ${comma(String(v))}`; }),
    날짜변환: (f) => transformText(t => t.replace(/(\d{4}\s*[.\-/년]\s*\d{1,2}\s*[.\-/월]\s*\d{1,2}\s*[.일]?(\s*\([일월화수목금토]\))?)|(\b\d{8}\b)|([‘']\d{2}\.\s*\d{1,2}\.\s*\d{1,2}\.?(\s*\([일월화수목금토]\))?)/g, (m) => { const d = parseDate(m); return d ? fmtDate(d, f) : m; })),
    셀합계: () => cellsTool((cells, s) => aggregate(cells, s, 'sum')),
    셀평균: () => cellsTool((cells, s) => aggregate(cells, s, 'avg')),
    셀번호: () => cellsTool((cells) => { cells.forEach((c, i) => { c.value = String(i + 1); }); }),
    셀쉼표넣기: () => cellsTool((cells) => cells.forEach(c => { c.value = comma(c.value); })),
    셀쉼표빼기: () => cellsTool((cells) => cells.forEach(c => { c.value = c.value.replace(/(\d),(?=\d{3})/g, '$1'); })),
    셀숫자만: () => cellsTool((cells) => cells.forEach(c => { c.value = c.value.replace(/[^\d.\-]/g, ''); })),
    셀괄호제거: () => cellsTool((cells) => cells.forEach(c => { c.value = c.value.replace(/\s*\([^)]*\)/g, ''); })),
    셀공백제거: () => cellsTool((cells) => cells.forEach(c => { c.value = c.value.replace(/\s+/g, ''); })),
  };
  function hl(color) { return Word.run(async (ctx) => { ctx.document.getSelection().font.highlightColor = color; await ctx.sync(); }); }
  function sortParas(cmp) {
    return withParas(async (ctx, sel, ps) => {
      if (ps.length < 2) throw new Error('두 줄 이상 선택해 주세요.');
      const texts = ps.map(p => p.text).sort(cmp);
      ps.forEach((p, i) => { if (p.text !== texts[i]) p.insertText(texts[i], 'Replace'); });
      await ctx.sync();
    });
  }
  function aggregate(cells, s, kind) {
    const vals = cells.map(c => num(c.value)).filter(v => v != null);
    if (!vals.length) throw new Error('선택한 칸에 숫자가 없어요.');
    const v = kind === 'sum' ? vals.reduce((a, b) => a + b, 0) : vals.reduce((a, b) => a + b, 0) / vals.length;
    const r = Math.round(v * 100) / 100;
    // 선택이 세로 한 줄이면 아래 칸, 가로 한 줄이면 오른쪽 칸에 적는다
    const rows = new Set(cells.map(c => c.rowIndex)), cols = new Set(cells.map(c => c.cellIndex));
    const last = cells[cells.length - 1];
    const target = cols.size === 1 && rows.size > 1 ? s.all.find(c => c.rowIndex === last.rowIndex + 1 && c.cellIndex === last.cellIndex)
      : rows.size === 1 && cols.size > 1 ? s.all.find(c => c.rowIndex === last.rowIndex && c.cellIndex === last.cellIndex + 1) : null;
    if (target) { target.value = comma(String(r)); return `${kind === 'sum' ? '합계' : '평균'} ${comma(String(r))}을(를) 옆 칸에 넣었어요.`; }
    return `${kind === 'sum' ? '합계' : '평균'}: ${comma(String(r))} (넣을 빈 칸이 없어 보여 드려요)`;
  }

  async function insertText(text) {
    await Word.run(async (ctx) => {
      let sel = ctx.document.getSelection(); sel.load('isEmpty'); await ctx.sync();
      if (!sel.isEmpty) sel = sel.getRange('End');
      const r = sel.insertText(text, 'Replace'); r.select('End'); await ctx.sync();
    });
  }
  async function selectedText() {
    return Word.run(async (ctx) => { const s = ctx.document.getSelection(); s.load('text'); await ctx.sync(); return s.text; });
  }

  root.EulfficeWord = { insertOps, applyFormat, TOOLS, bullet, BULLETS, insertText, selectedText, fmtDate, koreanNumber, calc, comma };
})(typeof self !== 'undefined' ? self : this);
