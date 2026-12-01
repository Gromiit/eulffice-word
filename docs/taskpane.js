/* 을피스 for Word — 작업창 화면 */
/* global Office, EulfficeWord, EulfficeEngine, EulfficeSettings */
(function () {
  'use strict';
  const $ = (s, el) => (el || document).querySelector(s);
  const h = (tag, attrs, ...kids) => {
    const e = document.createElement(tag);
    Object.entries(attrs || {}).forEach(([k, v]) => { if (k === 'on') Object.entries(v).forEach(([ev, fn]) => e.addEventListener(ev, fn)); else if (k === 'style') e.style.cssText = v; else if (v != null) e.setAttribute(k, v); });
    kids.flat().forEach(k => k != null && e.append(k.nodeType ? k : document.createTextNode(k)));
    return e;
  };

  // ----- 설정 -----
  const store = { get(k, d) { try { const v = localStorage.getItem('eulffice.' + k); return v == null ? d : JSON.parse(v); } catch (e) { return d; } }, set(k, v) { try { localStorage.setItem('eulffice.' + k, JSON.stringify(v)); } catch (e) { /* 무시 */ } } };
  EulfficeSettings.mapFonts = store.get('mapFonts', true);
  EulfficeSettings.scale = store.get('scale', 1);
  EulfficeSettings.cellLine = store.get('cellLine', 1);

  let toastT;
  function toast(msg, err) {
    const t = $('#toast'); t.textContent = msg; t.className = 'toast show' + (err ? ' err' : '');
    clearTimeout(toastT); toastT = setTimeout(() => { t.className = 'toast'; }, err ? 5000 : 2600);
  }
  async function guard(fn, okMsg) {
    try { const r = await fn(); toast(typeof r === 'string' ? r : okMsg || '완료했어요.'); return r; }
    catch (e) { console.error(e); toast(e && e.message ? e.message : '실패했어요.', true); }
  }

  let FORMS = [];
  const TABS = [
    ['base', '기본서식'], ['table', '표'], ['text', '글자·글머리'], ['char', '문자'], ['tools', '도구'], ['date', '날짜'], ['md', '보고서 문법'], ['agency', '기관별 양식'], ['settings', '설정'],
  ];
  let current = store.get('tab', 'base');

  // ----- op 설명 만들기 -----
  const rgbCss = (a) => `rgb(${a[0]},${a[1]},${a[2]})`;
  const SIDE = { 상: '위', 하: '아래', 좌: '왼쪽', 우: '오른쪽' };
  const LINE = ['없음', '실선', '긴 점선', '점선', '일점쇄선', '이점쇄선', '긴 점선', '원점선', '이중선', '가는+굵은', '굵은+가는', '삼중선'];
  function describe(ops) {
    const parts = []; let sw = null;
    for (const [k, n, ...a] of ops) {
      if (n === '폰트') parts.push(a[0]);
      else if (n === '휴먼명조') parts.push('휴먼명조');
      else if (n === '글자크기') parts.push(a[0] + 'pt');
      else if (n === '진하게') parts.push('굵게');
      else if (n === '글자색') sw = sw || a;
      else if (n === '표배경색') sw = sw || a;
      else if (n === '표테두리단일선' || n === '표단일선') parts.push(`${SIDE[a[0]] || a[0]} ${a[2] === 0 ? '선 없앰' : LINE[a[2]] || '선'}`);
      else if (n === '표테두리타입' && a.every(x => x === 0)) parts.push('바깥선 없앰');
      else if (n === '표내부선타입' && a.every(x => x === 0)) parts.push('안쪽선 없앰');
      else if (n === 'TableInsertLowerRow') parts.push('아래 줄 추가');
      else if (n === 'TableDeleteRow') parts.push('줄 지우기');
      else if (n === 'TableInsertLeftColumn') parts.push('왼쪽 칸 추가');
      else if (n === 'TableInsertRightColumn') parts.push('오른쪽 칸 추가');
      else if (n === 'TableDeleteColumn') parts.push('칸 지우기');
      else if (n === '셀세로정렬') parts.push(['위', '가운데', '아래'][a[0]] + ' 맞춤');
      else if (n === '가운데정렬' || n === 'ParagraphShapeAlignCenter') parts.push('가운데');
    }
    return { text: [...new Set(parts)].slice(0, 3).join(' · '), sw };
  }
  const FMT_LABEL = {
    기본표: '기본 표', 겉바속촉: '바깥 굵게 · 안 가늘게', 투명표: '선 없는 표', 샌드위치: '위아래만 굵게', 하단두줄: '아래 이중선', 점선표: '바깥 점선',
    엑셀표: '엑셀식 표', 엑셀표선: '엑셀식 선', 겉진검: '바깥 진한 검정', 겉진파: '바깥 진한 파랑', 겉진빨: '바깥 진한 빨강',
    상얇: '위 가는선', 상굵: '위 굵은선', 상투: '위 선 없앰', 상점: '위 점선', 하얇: '아래 가는선', 하굵: '아래 굵은선', 하투: '아래 선 없앰', 하점: '아래 점선',
    좌얇: '왼쪽 가는선', 좌굵: '왼쪽 굵은선', 좌투: '왼쪽 선 없앰', 좌점: '왼쪽 점선', 우얇: '오른쪽 가는선', 우굵: '오른쪽 굵은선', 우투: '오른쪽 선 없앰', 우점: '오른쪽 점선',
    셀상단: '칸 위쪽 맞춤', 셀중단: '칸 가운데 맞춤', 셀하단: '칸 아래쪽 맞춤', 표배경제거: '배경색 지우기', 하단행추가: '아래 줄 추가', 행제거: '줄 지우기',
    조직도상추: '위 줄 추가', 조직도하추: '아래 줄 추가', 조직도좌추: '왼쪽 칸 추가', 조직도우추: '오른쪽 칸 추가', 열제거: '칸 지우기', 좌측열추가: '왼쪽 칸 추가', 우측열추가: '오른쪽 칸 추가',
    글자검정: '검정 글자', 글자빨강: '빨강 글자', 글자파랑: '파랑 글자', 글자초록: '초록 글자', 글자하양: '흰 글자', 기본글자: '굵게 등 풀기', 진하게괄호: '굵게', 베이지: '베이지 형광',
    맑딕: '맑은 고딕', 휴명: '휴먼명조', 헤드: 'HY헤드라인M', 기본쓰기: '내어쓰기 풀기',
  };
  const labelOf = (f) => FMT_LABEL[f.label] || f.label.replace(/^맑딕(\d+)$/, '맑은 고딕 $1').replace(/^헤드(\d+)$/, 'HY헤드라인 $1').replace(/^휴명(\d+)$/, '휴먼명조 $1').replace(/^음영(\d+)$/, '칸 색 $1');

  // ----- 카드·칩 -----
  function card(f) {
    return h('button', { class: 'card', title: (f.notes && f.notes.length ? '참고: 로고 그림은 빠집니다' : '클릭하면 커서 위치에 넣습니다'), on: { click: () => insertForm(f) } },
      h('div', { class: 'thumb', style: f.t ? `background-image:url('sheets/sheet${f.t[0]}.jpg');background-position:${(f.t[1] % 10) * 100 / 9}% ${Math.floor(f.t[1] / 10) * 100 / 9}%` : '' }),
      h('div', { class: 'lbl' }, f.label), f.section && current === 'search' ? h('div', { class: 'sub' }, f.section) : null);
  }
  function chip(f) {
    const d = describe(f.ops);
    return h('button', { class: 'chip', title: d.text || '', on: { click: () => guard(() => EulfficeWord.applyFormat(f.ops), labelOf(f) + ' 적용') } },
      d.sw ? h('span', { class: 'sw', style: `background:${rgbCss(d.sw)}` }) : null, labelOf(f));
  }
  async function insertForm(f) {
    await guard(async () => {
      const out = await EulfficeWord.insertOps(f.ops);
      const extra = (f.notes && f.notes.length) ? ' (로고·배경 그림은 빠졌어요)' : '';
      return `‘${f.label}’ 넣었어요${extra}`;
    });
  }
  function grid(items) { return h('div', { class: 'grid' }, items.map(card)); }
  function sections(list, render) {
    const by = new Map(); list.forEach(f => { const k = f.section || ''; if (!by.has(k)) by.set(k, []); by.get(k).push(f); });
    const out = []; by.forEach((items, k) => { if (k) out.push(h('h3', {}, k)); out.push(render(items)); });
    return out;
  }

  // ----- 탭 화면 -----
  const VIEWS = {
    base() {
      return [h('p', { class: 'hint' }, '누르면 커서 자리에 양식이 들어갑니다. 글자를 고쳐서 쓰세요.'),
        ...sections(FORMS.filter(f => f.tab === 'base'), grid)];
    },
    table() {
      const items = FORMS.filter(f => f.tab === 'table');
      return [h('p', { class: 'hint' }, '표 안에 커서를 두거나 칸을 선택한 뒤 누르세요. 표 전체 모양은 커서만 두어도 표 전체에 적용됩니다.'),
        h('h3', {}, '표 계산·정리'),
        h('div', { class: 'chips' }, [['셀합계', '합계'], ['셀평균', '평균'], ['셀번호', '번호 매기기'], ['셀쉼표넣기', '쉼표 넣기'], ['셀쉼표빼기', '쉼표 빼기'], ['셀숫자만', '숫자만 남기기'], ['셀괄호제거', '괄호 지우기'], ['셀공백제거', '빈칸 지우기']]
          .map(([k, l]) => h('button', { class: 'chip', on: { click: () => guard(() => EulfficeWord.TOOLS[k]()) } }, l))),
        h('h3', {}, '표 모양'), h('div', { class: 'chips' }, items.filter(f => !/음영/.test(f.label)).map(chip)),
        h('h3', {}, '칸 색'), h('div', { class: 'chips' }, items.filter(f => /음영/.test(f.label)).map(chip))];
    },
    text() {
      const B = EulfficeWord.BULLETS;
      return [h('h3', {}, '공문 글머리'),
        h('p', { class: 'hint' }, '빈 줄에서 누르면 글머리가 들어가고, 여러 줄을 선택하고 누르면 글머리를 한꺼번에 바꿉니다.'),
        h('div', { class: 'chips' }, [['네모', '□ 큰 제목'], ['네모헤드', '□ 헤드라인'], ['동그라미', '○ 내용'], ['바', '- 세부'], ['당구장', '※ 참고'], ['별', '* 주석'], ['쌍별', '** 주석']]
          .map(([k, l]) => h('button', { class: 'chip', title: `${B[k].font} ${B[k].size}pt`, on: { click: () => guard(() => EulfficeWord.bullet(k), l + ' 적용') } }, l))),
        h('h3', {}, '글자·문단 서식'), h('p', { class: 'hint' }, '글자를 선택하고 누르세요.'),
        h('div', { class: 'chips' }, FORMS.filter(f => f.tab === 'text').map(chip))];
    },
    char() {
      return [h('p', { class: 'hint' }, '누르면 커서 자리에 들어갑니다.'),
        h('div', { class: 'chips' }, FORMS.filter(f => f.tab === 'char').map(f => {
          const t = f.ops.filter(o => o[1] === '문장' || o[1] === '문장쌈').map(o => o.slice(2).join('')).join('');
          return h('button', { class: 'chip big', title: f.label, on: { click: () => guard(() => EulfficeWord.insertOps(f.ops), `‘${t}’ 넣었어요`) } }, t.replace(/[-]|[\u{F0000}-\u{FFFFD}]/gu, '▣'));
        }))];
    },
    tools() {
      const T = EulfficeWord.TOOLS;
      const btn = (k, l, msg) => h('button', { class: 'chip', on: { click: () => guard(() => T[k](), msg) } }, l);
      const inp1 = h('input', { type: 'text', placeholder: '붙일 글자' });
      const f1 = h('input', { type: 'text', placeholder: '찾을 글자' }), f2 = h('input', { type: 'text', placeholder: '바꿀 글자' });
      return [h('p', { class: 'hint' }, '바꿀 글을 먼저 선택한 뒤 누르세요.'),
        h('h3', {}, '숫자·금액'),
        h('div', { class: 'chips' }, btn('금액한글화', '금액 한글로 (13400 → 금13,400원(금일만삼천사백원))'), btn('쉼표넣기', '숫자에 쉼표'), btn('쉼표빼기', '쉼표 빼기'), btn('계산', '계산하기 (1200*3)'), btn('만나이', '만 나이 (생년월일·주민번호)')),
        h('h3', {}, '줄 정리'),
        h('div', { class: 'chips' }, btn('여백정리', '빈칸 여러 개 → 하나'), btn('엔터정리', '여러 줄 → 한 줄'), btn('오름차순', '가나다순'), btn('내림차순', '가나다 거꾸로'), btn('짧은차순', '짧은 줄부터'), btn('맨앞제거', '맨 앞 글자 지우기'), btn('맨뒤제거', '맨 뒤 글자 지우기')),
        h('h3', {}, '앞뒤에 붙이기'),
        h('div', { class: 'row' }, inp1, h('button', { class: 'chip', on: { click: () => guard(() => T.앞에붙이기(inp1.value)) } }, '앞에'), h('button', { class: 'chip', on: { click: () => guard(() => T.뒤에붙이기(inp1.value)) } }, '뒤에')),
        h('h3', {}, '찾아 바꾸기 (선택 영역, 없으면 문서 전체)'),
        h('div', { class: 'row' }, f1, f2, h('button', { class: 'chip', on: { click: () => f1.value ? guard(() => T.바꾸기(f1.value, f2.value)) : toast('찾을 글자를 적어 주세요.', true) } }, '바꾸기')),
        h('h3', {}, '형광펜'),
        h('div', { class: 'chips' }, btn('형광노랑', '노랑'), btn('형광주황', '주황'), btn('형광초록', '초록'), btn('형광지우기', '지우기'))];
    },
    date() {
      const W = EulfficeWord, d0 = new Date();
      const add = (n) => { const d = new Date(); d.setDate(d.getDate() + n); return d; };
      const fmts = [['점요일', '2026. 5. 15.(금)'], ['점', '2026. 5. 15.'], ['붙임점', '2026.5.15.'], ['축약요일', '‘26. 5. 15.(금)'], ['월일요일', '5. 15.(금)'], ['한글', '2026년 5월 15일'], ['한글요일', '2026년 5월 15일(금)'], ['바', '2026-05-15']];
      const sel = h('select', {}, fmts.map(([k, l]) => h('option', { value: k }, l)));
      sel.value = store.get('datefmt', '점요일'); sel.addEventListener('change', () => store.set('datefmt', sel.value));
      const ins = (d) => guard(() => W.insertText(W.fmtDate(d, sel.value)), '날짜를 넣었어요');
      const monday = (off) => { const d = new Date(); const k = (d.getDay() + 6) % 7; d.setDate(d.getDate() - k + off); return d; };
      const range = (a, b) => guard(() => W.insertText(`${W.fmtDate(a, sel.value)} ~ ${W.fmtDate(b, '월일요일')}`), '기간을 넣었어요');
      return [h('h3', {}, '날짜 모양'), h('div', { class: 'row' }, sel),
        h('h3', {}, '날짜 넣기'),
        h('div', { class: 'chips' }, h('button', { class: 'chip', on: { click: () => ins(d0) } }, '오늘'), h('button', { class: 'chip', on: { click: () => ins(add(1)) } }, '내일'), h('button', { class: 'chip', on: { click: () => ins(add(-1)) } }, '어제'),
          h('button', { class: 'chip', on: { click: () => ins(add(7)) } }, '1주 뒤'),
          h('button', { class: 'chip', on: { click: () => range(monday(0), monday(4)) } }, '이번 주 월~금'),
          h('button', { class: 'chip', on: { click: () => range(monday(7), monday(11)) } }, '다음 주 월~금'),
          h('button', { class: 'chip', on: { click: () => range(new Date(d0.getFullYear(), d0.getMonth(), 1), new Date(d0.getFullYear(), d0.getMonth() + 1, 0)) } }, '이번 달'),
          h('button', { class: 'chip', on: { click: () => range(new Date(d0.getFullYear(), d0.getMonth() + 1, 1), new Date(d0.getFullYear(), d0.getMonth() + 2, 0)) } }, '다음 달'),
          h('button', { class: 'chip', on: { click: () => guard(() => W.insertText(`${String(new Date().getHours()).padStart(2, '0')}:${String(new Date().getMinutes()).padStart(2, '0')}`)) } }, '지금 시각')),
        h('h3', {}, '선택한 날짜 모양 바꾸기'),
        h('p', { class: 'hint' }, '2026.5.15, 2026-05-15, 20260515 같은 날짜를 선택하고 누르면 위에서 고른 모양으로 바꿉니다.'),
        h('div', { class: 'chips' }, h('button', { class: 'chip', on: { click: () => guard(() => W.TOOLS.날짜변환(sel.value), '날짜 모양을 바꿨어요') } }, '선택한 날짜 바꾸기'))];
    },
    md() {
      const ex = store.get('md', EXAMPLE);
      const ta = h('textarea', { spellcheck: 'false' }); ta.value = ex;
      ta.addEventListener('input', () => store.set('md', ta.value));
      return [h('p', { class: 'hint' }, '한 줄에 하나씩 ‘키워드:내용’으로 적고 만들기를 누르면 공문 모양 보고서가 됩니다. 을피스의 마크다운 기능과 같은 규칙입니다.'),
        ta,
        h('div', { class: 'row' }, h('button', { class: 'btn', on: { click: () => guard(() => EulfficeWord.insertOps([['P', '마크다운응용', ta.value]]), '보고서를 만들었어요') } }, 'Word에 만들기'),
          h('button', { class: 'btn ghost', on: { click: async () => { const t = await guard(() => EulfficeWord.selectedText()); if (t) { await guard(() => EulfficeWord.insertOps([['P', '마크다운응용', t]]), '선택한 글로 보고서를 만들었어요'); } } } }, '선택한 글로 만들기'),
          h('button', { class: 'chip', on: { click: () => { ta.value = EXAMPLE; store.set('md', EXAMPLE); } } }, '예시로 되돌리기')),
        h('h3', {}, '쓸 수 있는 키워드'),
        h('div', { class: 'box kv' }, ...[['제목', '파란 제목 상자'], ['소제목 / 로마소제목', '번호 붙은 소제목 띠 (1, 2… / Ⅰ, Ⅱ…)'], ['네모', '□ 큰 항목'], ['원 (동그라미)', '○ 내용'], ['원1 ~ 원10', '① ② 번호 내용'], ['바', '- 세부 내용'], ['당구장', '※ 참고'], ['별 / 주석2', '* 주석 / ** 주석'], ['일시, 장소, 대상, 내용, 목적, 방법…', '○ 일시: 처럼 굵은 항목명'], ['참석대상, 주요내용, 제출방법…', '○ 항목명: 내용'], ['일시장소', '○ 일시/장소:'], ['서론 / 배경', '테두리 상자'], ['참고', '새 쪽 + ‘참고1’ 제목'], ['표', '표:칸1:칸2:칸3 (첫 줄은 머리글)'], ['시간계획표', '시간계획표:09:00:09:30:30\':내용:비고'], ['심사기준표', '심사기준표:구분:내용1:내용2:배점'], ['(콜론 없는 줄)', '빈 줄']]
          .flatMap(([k, v]) => [h('code', {}, k), h('span', {}, v)]))];
    },
    agency() {
      const groups = [...new Set(FORMS.filter(f => f.tab === 'agency').map(f => f.group))];
      const sel = h('select', { class: 'full' }, groups.map(g => h('option', { value: g }, g.replace('/', ' · '))));
      sel.value = store.get('agency', groups.find(g => /행정안전부/.test(g)) || groups[0]);
      const box = h('div');
      const draw = () => {
        store.set('agency', sel.value); box.innerHTML = '';
        const items = FORMS.filter(f => f.tab === 'agency' && f.group === sel.value);
        const ins = items.filter(f => f.kind === 'insert'), fmt = items.filter(f => f.kind === 'format');
        if (ins.length) box.append(h('h3', {}, '양식'), grid(ins));
        if (fmt.length) box.append(h('h3', {}, '서식 (선택 영역에 적용)'), h('div', { class: 'chips' }, fmt.map(chip)));
      };
      sel.addEventListener('change', draw); draw();
      return [h('p', { class: 'hint' }, '을피스에 들어 있던 기관별 보고서 양식입니다. 기관 로고·표어 그림은 빠져 있으니 학생회에 맞게 글만 바꿔 쓰세요.'), sel, box];
    },
    settings() {
      const c1 = h('input', { type: 'checkbox' }); c1.checked = EulfficeSettings.mapFonts;
      c1.addEventListener('change', () => { EulfficeSettings.mapFonts = c1.checked; store.set('mapFonts', c1.checked); toast('저장했어요'); });
      const sc = h('select', {}, [[1, '100% (A4, 좌우 여백 20mm 기준)'], [0.9, '90%'], [0.8, '80% (Word 기본 여백)']].map(([v, l]) => h('option', { value: v }, l)));
      sc.value = String(EulfficeSettings.scale); sc.addEventListener('change', () => { EulfficeSettings.scale = Number(sc.value); store.set('scale', EulfficeSettings.scale); toast('저장했어요'); });
      const cl = h('select', {}, [[1, '1.0 (칸 아래 여백 없음)'], [1.15, '1.15'], [0, '원래 양식대로 (160%)']].map(([v, l]) => h('option', { value: v }, l)));
      cl.value = String(EulfficeSettings.cellLine); cl.addEventListener('change', () => { EulfficeSettings.cellLine = Number(cl.value); store.set('cellLine', EulfficeSettings.cellLine); toast('저장했어요. 다음에 넣는 양식부터 적용돼요'); });
      return [h('div', { class: 'box' },
        h('label', { class: 'opt' }, c1, h('span', {}, h('b', {}, 'Mac 글꼴로 바꾸기'), h('br'), '휴먼명조·HY헤드라인M 같은 한글(HWP) 글꼴을 Mac에 있는 AppleMyungjo·Apple SD Gothic Neo로 바꿔 넣습니다. HWP 글꼴을 설치했다면 끄세요.')),
        h('div', { class: 'row' }, h('b', {}, '표 너비'), sc),
        h('div', { class: 'row' }, h('b', {}, '표 칸 줄간격'), cl),
        h('p', { class: 'hint' }, '을피스 양식은 A4에 좌우 여백 20mm(본문 폭 170mm)를 기준으로 그려져 있습니다. 함께 드린 ‘을피스 A4 기본.dotx’로 새 문서를 만들면 100%로 딱 맞습니다.')),
        h('div', { class: 'box' }, h('b', {}, '이 추가 기능에 대해'),
          h('p', { class: 'hint' }, `을피스(HWP용) 프로그램을 실행하지 않고 내부 구조만 읽어서, 한글에 내리던 명령을 Word 표·문단으로 다시 그린 것입니다. 양식 ${FORMS.filter(f => f.kind === 'insert').length}개, 서식 버튼 ${FORMS.filter(f => f.kind === 'format').length}개가 들어 있습니다. 로고 그림, 엑셀·파워포인트 연동, 한글 전용 기능(쪽 이동 등)은 빠졌습니다.`))];
    },
    search(q) {
      const words = q.toLowerCase().split(/\s+/).filter(Boolean);
      const hit = FORMS.filter(f => f.kind === 'insert' && words.every(w => (f.label + ' ' + (f.section || '') + ' ' + (f.group || '')).toLowerCase().includes(w)));
      if (!hit.length) return [h('div', { class: 'empty' }, '찾는 양식이 없어요.')];
      return [h('p', { class: 'hint' }, `${hit.length}개 찾음`), grid(hit.slice(0, 120))];
    },
  };

  const EXAMPLE = [
    '제목:2026학년도 학생회 체육대회 운영 계획',
    '네모:추진 배경',
    '원:학생 간 화합과 건강한 학교 문화 조성',
    '원:학생 자치 활동 활성화',
    '네모:행사 개요',
    '일시:2026. 5. 15.(금) 09:00~15:00',
    '장소:본교 운동장 및 체육관',
    '대상:전교생 및 교직원',
    '네모:세부 일정',
    "시간계획표:09:00:09:30:30':개회식:운동장",
    "시간계획표:09:30:12:00:150':오전 종목(계주, 줄다리기):운동장",
    "시간계획표:13:00:14:30:90':오후 종목(피구, 배구):체육관",
    "시간계획표:14:30:15:00:30':시상 및 폐회:운동장",
    '네모:소요 예산',
    '표:구분:세부 내용:금액',
    '표:시상품:종목별 1~3위:300,000원',
    '표:간식:참가 학생 간식:500,000원',
    '당구장:학생회비 및 학교 예산으로 집행',
    '네모:향후 계획',
    '원:종목별 참가 신청 접수(~5. 1.)',
    '바:학급별 대표 선수 명단 제출',
  ].join('\n');

  function render() {
    const q = $('#q').value.trim();
    const view = $('#view'); view.innerHTML = '';
    if (q) { view.append(...VIEWS.search(q)); return; }
    view.append(...VIEWS[current]());
  }
  function drawTabs() {
    const nav = $('#tabs'); nav.innerHTML = '';
    TABS.forEach(([k, l]) => nav.append(h('button', { role: 'tab', 'aria-selected': String(k === current && !$('#q').value.trim()), on: { click: () => { current = k; store.set('tab', k); $('#q').value = ''; drawTabs(); render(); window.scrollTo(0, 0); } } }, l)));
  }

  async function boot() {
    try { FORMS = await (await fetch('data/forms.json')).json(); } catch (e) { toast('양식 목록을 불러오지 못했어요. 인터넷 연결을 확인해 주세요.', true); }
    if (!TABS.some(t => t[0] === current)) current = 'base';
    drawTabs(); render();
    $('#q').addEventListener('input', () => { drawTabs(); render(); });
  }
  if (window.Office) Office.onReady(() => boot()); else boot();
})();
