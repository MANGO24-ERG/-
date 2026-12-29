'use strict';
/* 교환·반품 정산 도구: 구글 시트(xlsx) → 회사별 엑셀 양식. 모든 처리는 이 PC의 브라우저 안에서만 한다. */
const NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const RNS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const COMPANIES = ['갓', '엠티', '피파'];
// 회사 이름이 앞에 없는 쇼핑몰 → [회사, 탭]
const NO_PREFIX = { '에이블리': ['갓', '에이블리'], '롯데온': ['갓', '롯데온'], '토스': ['갓', '토스'], '토스쇼핑': ['갓', '토스'],
  '이지웰': ['갓', '이지웰'], '베네피아': ['갓', '베네피아'], '11번가': ['갓', '11번가'], '카카오톡스토어': ['갓', '카카오'], '카카오': ['갓', '카카오'],
  '무신사': ['피파', '무신사'], 'FFM': ['피파', 'FFM'], 'FFM몰': ['피파', 'FFM'] };
const SKIP_TABS = ['입금내역', '목록'];

const xml = s => new DOMParser().parseFromString(s, 'application/xml');
const els = (node, name) => Array.from(node.getElementsByTagNameNS(NS, name));
const colNo = ref => [...ref.match(/^[A-Z]+/)[0]].reduce((n, c) => n * 26 + c.charCodeAt(0) - 64, 0);
const colName = n => { let s = ''; while (n) { s = String.fromCharCode(65 + (n - 1) % 26) + s; n = Math.floor((n - 1) / 26); } return s; };
const clean = v => String(v == null ? '' : v).replace(/\s+/g, ' ').trim();
const tabKey = s => clean(s).replace(/\s/g, '').replace(/^G마켓$/i, '지마켓');

async function openBook(data) {
  const zip = await JSZip.loadAsync(data);
  const read = p => zip.file(p) ? zip.file(p).async('string') : Promise.resolve(null);
  const wb = xml(await read('xl/workbook.xml'));
  const rels = xml(await read('xl/_rels/workbook.xml.rels'));
  const target = {};
  for (const r of Array.from(rels.getElementsByTagName('Relationship'))) {
    const t = r.getAttribute('Target');
    target[r.getAttribute('Id')] = t.startsWith('/') ? t.slice(1) : 'xl/' + t;
  }
  const ssText = await read('xl/sharedStrings.xml');
  const strings = ssText ? els(xml(ssText), 'si').map(si => els(si, 't').filter(t => t.parentNode.localName !== 'rPh').map(t => t.textContent).join('')) : [];
  const sheets = els(wb, 'sheet').map(s => ({ name: s.getAttribute('name'), path: target[s.getAttributeNS(RNS, 'id')] }));
  return { zip, read, strings, sheets };
}

function cellValue(c, strings) {
  const t = c.getAttribute('t');
  if (t === 'inlineStr') return els(c, 't').map(x => x.textContent).join('');
  const v = els(c, 'v')[0];
  if (!v) return '';
  if (t === 's') return strings[+v.textContent];
  if (t === 'str' || t === 'e') return v.textContent;
  return Number(v.textContent);
}

/** 시트를 [행번호, {열번호: 값}] 목록으로 읽는다 */
async function readRows(book, sheet) {
  const doc = xml(await book.read(sheet.path));
  return els(doc, 'row').map(row => {
    const cells = {};
    for (const c of els(row, 'c')) { const v = cellValue(c, book.strings); if (v !== '') cells[colNo(c.getAttribute('r'))] = v; }
    return [+row.getAttribute('r'), cells];
  });
}

/** 날짜 칸 → 월*100+일 (모르면 0) */
function monthDay(v) {
  if (typeof v === 'number') {
    if (v > 40000 && v < 60000) { const d = new Date(Math.round((v - 25569) * 86400000)); return (d.getUTCMonth() + 1) * 100 + d.getUTCDate(); }
    return v > 100000 ? v % 10000 : 0;
  }
  const m = clean(v).match(/(?:^|\D)(\d{1,2})[\/.\-](\d{1,2})/);
  return m ? +m[1] * 100 + +m[2] : 0;
}

const orderText = v => typeof v === 'number' ? v.toFixed(0) : clean(v);

async function readSource(book, tabName) {
  const sheet = book.sheets.find(s => s.name === tabName);
  if (!sheet) throw new Error(`시트에 "${tabName}" 탭이 없습니다.`);
  const rows = await readRows(book, sheet);
  const head = {};
  for (const [k, v] of Object.entries(rows[0] ? rows[0][1] : {})) head[clean(v)] = +k;
  for (const need of ['쇼핑몰', '수령인명', '주문번호', 'CS종류', '사유', '배송비'])
    if (!head[need]) throw new Error(`"${tabName}" 탭 첫 줄에 "${need}" 제목이 없습니다.`);
  return rows.slice(1).map(([row, c]) => ({
    row, date: monthDay(c[1]), mall: clean(c[head['쇼핑몰']]), name: clean(c[head['수령인명']]), product: clean(c[head['상품명']]),
    order: orderText(c[head['주문번호']]), cs: clean(c[head['CS종류']]), reason: clean(c[head['사유']]), fee: clean(c[head['배송비']]),
  })).filter(r => r.mall || r.order || r.name);
}

function route(mall) {
  const m = mall.replace(/\s/g, '').replace(/^핖/, '피파');
  const co = COMPANIES.find(c => m.startsWith(c));
  if (co) return [co, tabKey(m.slice(co.length))];
  // 무신사·FFM 은 표기가 조금 달라도 피파스포츠
  if (m.includes('무신사')) return ['피파', '무신사'];
  if (/^FFM/i.test(m)) return ['피파', 'FFM'];
  return NO_PREFIX[m] ? [NO_PREFIX[m][0], tabKey(NO_PREFIX[m][1])] : null;
}

/** 시트 한 줄 → 양식 한 줄. check 에는 사람이 확인할 이유를 담는다 */
function classify(r) {
  const out = { ...r, kind: r.cs.includes('교환') ? '교환' : '반품', fault: '구매자', pay: '사이트결제', note: '', amount: '', depositor: '', paidOn: '', check: [] };
  if (/입금\s*완료/.test(r.reason)) {
    out.pay = '계좌입금';
    const who = r.reason.split(/입금\s*완료/)[0].replace(/단순변심/g, '').replace(/[()\s]+/g, ' ').trim().replace(/\s*(으로|로)$/, '');
    out.depositor = who || r.name;
    if (who) out.note = `${who} 입금`;
    out.amount = 6000;
  } else if (/보상\s*승인/.test(r.reason)) {
    out.note = '보상승인';
  } else if (r.fee === '판매자' || r.cs.includes('오배송')) {
    out.fault = '판매자'; out.pay = '차감'; out.kind = '반품';
    if (/보상\s*반려/.test(r.reason)) out.note = '보상반려';
    else if (r.cs.includes('오배송')) out.note = '오배송';
    else if (/문자\s*완/.test(r.reason)) out.note = '전화 X 문자 X';
    else out.note = '제품하자';
    out.check.push('판매자 귀책: 특이사항 확인');
  } else if (r.fee !== '고객') {
    out.check.push(`배송비가 "${r.fee || '빈칸'}": 귀책사유와 결제방식 확인`);
  }
  if (!r.order) out.check.push('주문번호 없음');
  if (!r.cs) out.check.push('CS종류 없음');
  return out;
}

/** 입금내역 탭: 이번 달 이전 거래는 지우고, 남은 줄을 돌려준다 */
function bankRows(rows, month) {
  const hi = rows.findIndex(([, c]) => Object.values(c).some(v => /입금(액|일)/.test(String(v))));
  if (hi < 0) return { keep: [], drop: [], cols: {} };
  const cols = {};
  for (const [k, v] of Object.entries(rows[hi][1])) {
    const h = clean(v);
    if (/거래일시|입금일시/.test(h)) cols.date = +k;
    if (/입금액/.test(h)) cols.amount = +k;
  }
  const keep = [], drop = [];
  for (const [row, c] of rows.slice(hi + 1)) {
    if (!Object.keys(c).length) continue;
    const md = monthDay(c[cols.date]);
    const m = Math.floor(md / 100);
    const old = m && (month - m + 12) % 12 > 0 && (month - m + 12) % 12 < 6;
    (old ? drop : keep).push({ row, c, md });
  }
  return { keep, drop, cols };
}

function matchDeposits(recs, bank) {
  const used = new Set();
  const squash = v => clean(v).replace(/\s/g, '');
  const amountOf = b => Number(String(b.c[bank.cols.amount] || 0).replace(/,/g, ''));
  const find = (name, exact) => bank.keep.find(b => !used.has(b.row) && b.md && amountOf(b) > 0 && Object.values(b.c).some(v => {
    const t = squash(v);
    return t === name || (!exact && name.length >= 2 && t.startsWith(name));
  }));
  const take = (r, hit) => {
    used.add(hit.row);
    r.amount = amountOf(hit);
    if (hit.md) r.paidOn = `${Math.floor(hit.md / 100)}/${hit.md % 100}`;
  };
  const paid = recs.filter(x => x.pay === '계좌입금');
  for (const exact of [true, false]) for (const r of paid) {
    const hit = !r.paidOn && find(squash(r.depositor), exact);
    if (hit) take(r, hit);
  }
  for (const r of paid) if (!r.paidOn) r.check.push('입금내역에서 입금자를 못 찾음: 금액·입금자 확인');
  // 시트에 "입금완료"가 없어도 수령인 이름으로 입금이 있으면 계좌입금으로 본다
  for (const r of recs.filter(x => x.pay === '사이트결제' && !x.note)) {
    const hit = find(squash(r.name), true);
    if (!hit) continue;
    take(r, hit);
    r.pay = '계좌입금'; r.depositor = r.name;
    r.check.push('시트에는 입금완료 표시가 없지만 입금내역에 같은 이름이 있어 계좌입금으로 넣음');
  }
  return bank.keep.filter(b => !used.has(b.row) && b.md && amountOf(b) > 0).map(b => ({ md: b.md, amount: amountOf(b),
    text: Object.values(b.c).filter(v => typeof v === 'string' && !/^[\d.\-: ]+$/.test(v)).join(' · ') }));
}

const FIELD = { '쇼핑몰주문번호': 'order', '수령자명': 'name', '반품/교환여부': 'kind', '귀책사유': 'fault', '결제방식': 'pay', '입금방식': 'pay',
  '정산여부': 'paidOn', '특이사항': 'note', '계좌이체': 'amount', '입금자명': 'depositor', '상품주문번호': 'itemOrder' };

function setCell(doc, row, col, style, value) {
  const ref = colName(col) + row.getAttribute('r');
  let c = els(row, 'c').find(x => x.getAttribute('r') === ref);
  if (!c) {
    c = doc.createElementNS(NS, 'c'); c.setAttribute('r', ref);
    if (style) c.setAttribute('s', style);
    row.insertBefore(c, els(row, 'c').find(x => colNo(x.getAttribute('r')) > col) || null);
  }
  c.removeAttribute('t');
  while (c.firstChild) c.removeChild(c.firstChild);
  if (value === '' || value == null) return;
  const add = (parent, name, text) => { const e = doc.createElementNS(NS, name); if (text != null) e.textContent = text; parent.appendChild(e); return e; };
  if (typeof value === 'number') add(c, 'v', value);
  else if (value.formula) add(c, 'f', value.formula);
  else { c.setAttribute('t', 'inlineStr'); add(add(c, 'is'), 't', value); }
}

function getRow(doc, n) {
  const data = els(doc, 'sheetData')[0];
  const rows = els(data, 'row');
  let row = rows.find(r => +r.getAttribute('r') === n);
  if (!row) { row = doc.createElementNS(NS, 'row'); row.setAttribute('r', n); data.insertBefore(row, rows.find(r => +r.getAttribute('r') > n) || null); }
  row.removeAttribute('spans');
  return row;
}

const PAY_ORDER = { '계좌입금': 0, '사이트결제': 1, '차감': 2, '동봉': 3, '생략': 4 };
const sortRecs = a => a.sort((x, y) => PAY_ORDER[x.pay] - PAY_ORDER[y.pay] || (x.note === '보상승인' ? 0 : 1) - (y.note === '보상승인' ? 0 : 1)
  || (x.kind === '교환' ? 0 : 1) - (y.kind === '교환' ? 0 : 1) || x.date - y.date || x.row - y.row);

function writeTab(doc, strings, recs) {
  const head = els(getRow(doc, 1), 'c').map(c => [colNo(c.getAttribute('r')), clean(cellValue(c, strings)).replace(/\s/g, '')]);
  const cols = {};
  for (const [n, h] of head) if (FIELD[h]) cols[FIELD[h]] = n;
  if (!cols.order) return false;
  const styleOf = {};
  for (const c of els(getRow(doc, 2), 'c')) styleOf[colNo(c.getAttribute('r'))] = c.getAttribute('s');
  for (const row of els(doc, 'row')) if (+row.getAttribute('r') > 1)
    for (const c of els(row, 'c')) { c.removeAttribute('t'); while (c.firstChild) c.removeChild(c.firstChild); }
  sortRecs(recs).forEach((rec, i) => {
    const row = getRow(doc, i + 2);
    for (const [field, col] of Object.entries(cols)) setCell(doc, row, col, styleOf[col], rec[field]);
  });
  const paid = recs.filter(r => r.amount !== '').length;
  if (paid && cols.amount) setCell(doc, getRow(doc, recs.length + 2), cols.amount, styleOf[cols.amount],
    { formula: `SUM(${colName(cols.amount)}2:${colName(cols.amount)}${recs.length + 1})` });
  return true;
}

async function fillForm(company, data, records, month) {
  const book = await openBook(data);
  const out = new XMLSerializer();
  const mine = records.filter(r => r.to && r.to[0] === company);
  let unmatched = [];
  const bankSheet = book.sheets.find(s => s.name === '입금내역');
  if (bankSheet) {
    const bank = bankRows(await readRows(book, bankSheet), month);
    unmatched = matchDeposits(mine, bank);
    if (bank.drop.length) {
      const doc = xml(await book.read(bankSheet.path));
      for (const d of bank.drop) for (const c of els(getRow(doc, d.row), 'c')) { c.removeAttribute('t'); while (c.firstChild) c.removeChild(c.firstChild); }
      book.zip.file(bankSheet.path, out.serializeToString(doc));
    }
  } else matchDeposits(mine, { keep: [], cols: {} });
  const counts = {};
  for (const sheet of book.sheets) {
    if (SKIP_TABS.includes(sheet.name)) continue;
    const recs = mine.filter(r => r.to[1] === tabKey(sheet.name));
    const doc = xml(await book.read(sheet.path));
    if (writeTab(doc, book.strings, recs)) {
      book.zip.file(sheet.path, out.serializeToString(doc));
      recs.forEach(r => { r.done = true; });
      counts[sheet.name] = recs.length;
    }
  }
  // 수식 계산 순서 파일은 지워야 엑셀이 "복구" 경고 없이 다시 계산한다
  if (book.zip.file('xl/calcChain.xml')) {
    book.zip.remove('xl/calcChain.xml');
    for (const p of ['[Content_Types].xml', 'xl/_rels/workbook.xml.rels'])
      book.zip.file(p, (await book.read(p)).replace(/<(Override|Relationship)\b[^>]*calcChain[^>]*\/>/g, ''));
  }
  let wb = await book.read('xl/workbook.xml');
  if (!/fullCalcOnLoad/.test(wb)) wb = wb.replace('<calcPr', '<calcPr fullCalcOnLoad="1"');
  book.zip.file('xl/workbook.xml', wb);
  return { zip: book.zip, counts, unmatched };
}
