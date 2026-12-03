// node --test tests/
const test = require('node:test');
const assert = require('node:assert');
const L = require('./load.js').load();

const sheet = [
  [null, null, null, null, null, null, null, null],
  [null, 'Item', '계약 구분', '업체명', '단가', 'CUR', '계약시작', '계약종료', 'MOQ', 'UOM', 'Description', 'Product\n Name'],
  [null, 'KERC00067', 'LTA', 'AKZO', 1, 'USD', '2026-01-01', '2028-12-31', '없음', 'KT', 'TOP COAT', 'A'],
  [null, 'KERC00016', 'LTA', 'PPG', 68, 'USD', '2025-01-01', '2026-12-31', '없음', 'KT', 'PRIMER', ''],
  [null, 'KERN00089-001', '3PP', 'Syensqo', 105, 'USD', '2026-01-01', '2026-12-31', 6000, 'FT2', 'FILM', ''],
  [null, 'KERN00089-001', '3PP', 'Syensqo', 130, 'USD', '2027-01-01', '2027-12-31', 6000, 'FT2', 'FILM', ''],
  [null, 'KERC00999', 'LTA', 'AKZO', 9, 'EUR', '2026-01-01', '2028-12-31', '없음', 'LI', 'X', ''],
  [null, 'KERC00999', 'LTA', 'Mapaero', 7, 'EUR', '2026-01-01', '2028-12-31', '없음', 'LI', 'X', ''],
];
const contracts = L.parseContracts_(sheet);

test('머리글 위치·줄바꿈 머리글을 인식한다', () => {
  assert.strictEqual(contracts.length, 6);
  assert.strictEqual(contracts[0].product, 'A');
  assert.strictEqual(contracts[0].row, 3);
});

test('소요제기 붙여넣기 파싱 (탭·공백, 머리글 건너뜀)', () => {
  const p = L.parseRequest_('품번\t수량\nkerc00067\t1,200\t787AB / 737WL\nKERC00016 10\n\nKERX abc');
  assert.deepStrictEqual(p.requests.map(r => [r.item, r.qty, r.program]),
    [['KERC00067', 1200, '787AB / 737WL'], ['KERC00016', 10, '']]);
  assert.deepStrictEqual(p.skipped, [1, 5]);
});

test('품목별 Need-by-date로 계약/Spot과 연도별 단가를 판정한다', () => {
  const today = L.toDate_('2026-10-07');
  const q = L.parseRequest_('KERC00067 1 2027-03-01\nKERC00016 1 2026-12-15\nKERC00016 1 2027-02-01\nKERN00089-001 1 2026-11-30\nKERN00089-001 1 2027-05-01\nNOPE 1 2026-12-01\nKERC00999 1 2026-12-01').requests;
  const r = L.classify_(q, contracts, today);
  assert.deepStrictEqual(r.map(x => x.status), ['계약', '계약', 'Spot', '계약', '계약', 'Spot', '계약']);
  assert.match(r[2].reason, /Need-by 시점 계약 만료 \(PPG, 2026-12-31 종료\)/);
  assert.strictEqual(r[3].candidates[0].price, 105);
  assert.strictEqual(r[4].candidates[0].price, 130);
  assert.strictEqual(r[5].reason, '계약 없음 · DB 미등록 자재');
  assert.deepStrictEqual(r[6].candidates.map(c => c.supplier), ['Mapaero', 'AKZO']);
});

test('Need-by-date가 없으면 작성일로 판정하고 경고', () => {
  const r = L.classify_(L.parseRequest_('KERC00016 1').requests, contracts, L.toDate_('2026-10-07'));
  assert.strictEqual(r[0].status, '계약');
  assert.match(r[0].warnings[0], /Need-by-date 없음/);
});

test('업체·통화별 요약', () => {
  const g = L.summarize_([
    { supplier: 'PPG', cur: 'USD', priceMode: 'LTA', qty: 300, price: 1, material: 'Primer' },
    { supplier: 'PPG', cur: 'USD', priceMode: 'LTA', qty: 100, price: 2, material: 'Sealant' },
    { supplier: 'PPG', cur: 'USD', priceMode: 'LTA', qty: 10, price: 3, material: 'Sealant' },
  ]);
  assert.strictEqual(g.length, 1);
  assert.deepStrictEqual([g[0].count, g[0].qty, g[0].amount, g[0].mainMaterial], [3, 410, 530, 'Sealant']);
});

test('Need-by-date 여러 표기 인식, Program은 나머지 칸', () => {
  const p = L.parseRequest_('KERC00067\t5\t2027-01-15\nKERC00016\t3\t2027. 2. 1.\t787AB\nKERC00016 3 12/20/2026 737WL FSF\nKERC00016 1');
  assert.deepStrictEqual(p.requests.map(r => [L.fmtDate_(r.needBy), r.program]),
    [['2027-01-15', ''], ['2027-02-01', '787AB'], ['2026-12-20', '737WL FSF'], ['', '']]);
});

test('리드타임 기준 Need-by 경고', () => {
  assert.strictEqual(L.leadDays_('10-12wks'), 84);
  assert.strictEqual(L.leadDays_('30 days'), 30);
  assert.strictEqual(L.leadDays_(''), null);
  const c = L.parseContracts_([
    ['Item', '계약 구분', '업체명', '단가', 'CUR', '계약시작', '계약종료', 'Leadtime'],
    ['A1', 'LTA', 'PPG', 1, 'USD', '2025-01-01', '2028-12-31', '10-12wks'],
  ]);
  const r = L.classify_(L.parseRequest_('A1 1 2026-11-01\nA1 1 2027-02-01\nA1 1 2026-10-01').requests, c, L.toDate_('2026-10-07'));
  assert.deepStrictEqual(r.map(x => x.warnings), [['리드타임(10-12wks) 부족'], [], ['Need-by가 작성일보다 이전']]);
});

test('Program·Ship Form·Lead Time 열 이름 인식', () => {
  const c = L.parseContracts_([
    ['Item', '업체명', 'Program', 'Ship Form', 'Lead Time', 'Material'],
    ['A1', 'PPG', '787AB / 737WL', 'Ocean', '10-12wks', 'Primer'],
  ])[0];
  assert.deepStrictEqual([c.program, c.shipFrom, c.leadtime, c.material], ['787AB / 737WL', 'Ocean', '10-12wks', 'Primer']);
});

test('공백이 들어간 품번 (탭·공백 붙여넣기 모두)', () => {
  const p = L.parseRequest_('10-60754-279 42L\t50\t2027-06-10\n10-60754-279  42L 50 2027-06-10 787AB\nKERC00053 50 2027-06-10');
  assert.deepStrictEqual(p.requests.map(r => [r.item, r.qty, L.fmtDate_(r.needBy), r.program]),
    [['10-60754-279 42L', 50, '2027-06-10', ''], ['10-60754-279 42L', 50, '2027-06-10', '787AB'], ['KERC00053', 50, '2027-06-10', '']]);
});

test('MOQ 미달 경고', () => {
  const c = L.parseContracts_([['Item', '업체명', '단가', '계약시작', '계약종료', 'MOQ'], ['A1', 'S', 1, '2026-01-01', '2028-12-31', '6,000'], ['B1', 'S', 1, '2026-01-01', '2028-12-31', '-']]);
  const r = L.classify_(L.parseRequest_('A1 50 2027-06-10\nA1 6000 2027-06-10\nB1 1 2027-06-10').requests, c, L.toDate_('2026-11-09'));
  assert.deepStrictEqual(r.map(x => x.warnings), [['수량 50 → MOQ(최소 6000) · 6000개로 주문'], [], []]);
});

test('구매내역서 계획: 통화 2개, 업체 2개', () => {
  const base = L.toDate_('2026-11-10');
  const lines = [
    { item: 'A', qty: 10, needBy: L.toDate_('2027-06-10'), supplier: 'AKZO', cur: 'USD', price: 2, priceMode: 'LTA', material: 'Primer', shipFrom: 'Air', leadtime: '10-12wks' },
    { item: 'B', qty: 5, needBy: L.toDate_('2027-06-10'), supplier: 'Mapaero', cur: 'EUR', price: 3, priceMode: 'LTA', material: 'Base', shipFrom: '', leadtime: '' },
  ];
  const ops = L.buildPurchasePlan_(lines, ['USD', 'EUR'], { USD: 1350, EUR: 1500 }, base);
  const get = (s, r, c) => (ops.filter(o => o.op === 'set' && o.s === s && o.r === r && o.c === c).pop() || {}).v;
  // 세부내역: 통화 2개(원화 품목 없음 → TTL(KRW) 줄 없음) → 머리글 7행, 데이터 8~9행
  assert.strictEqual(get('구매세부내역', 7, 2), 'L/I');
  assert.strictEqual(get('구매세부내역', 8, 4), 'A');
  assert.deepStrictEqual([get('구매세부내역', 3, 10), get('구매세부내역', 4, 10), get('구매세부내역', 5, 10)], ['TTL(USD)', 'TTL(EUR)', 'Total']);
  assert.strictEqual(get('구매세부내역', 5, 11), '=K3*$P$2+K4*$Q$2');
  assert.ok(!ops.some(o => o.op === 'set' && o.v === 'TTL(KRW)'));
  assert.deepStrictEqual(get('구매세부내역', 8, 20), { date: '2027-06-10' });
  // 비어 있는 Ship From·Leadtime·Program은 노란 칸
  const bg = ops.filter(o => o.op === 'bg' && o.s === '구매세부내역').map(o => o.r + ',' + o.c);
  assert.deepStrictEqual(bg, ['8,3', '9,3', '9,12', '9,13']);
  // 요약: 업체 2줄, CUR 합계 2줄, 총합계
  assert.strictEqual(get('구매요약', 3, 8), '구매금액');
  assert.strictEqual(get('구매요약', 6, 2), 'CUR 별 합계');
  assert.strictEqual(get('구매요약', 8, 8), "=H6*'구매세부내역'!$P$2+H7*'구매세부내역'!$Q$2");
  // 구매일정: 11월부터 12개월, 2026년(2개월) / 2027년(10개월)
  assert.strictEqual(get('구매일정', 5, 5), 11);
  assert.strictEqual(get('구매일정', 5, 27), 10);
  const merges = ops.filter(o => o.op === 'merge' && o.s === '구매일정');
  assert.deepStrictEqual(merges.filter(o => o.r1 === 4).map(o => [o.c1, o.c2]), [[5, 8], [9, 28]]);   // 연도
  assert.strictEqual(merges.filter(o => o.r1 === 5).length, 12);                                        // 달마다 2칸
});

test('화면 표 입력: Program·Ship·Tax 전달, 빈 행 무시', () => {
  const p = L.parseRows_([
    { item: ' kerc00053 ', qty: '50', needBy: '2027-06-10', program: '787AB', shipFrom: 'Ocean', taxCode: '1' },
    { item: '', qty: '' },
    { item: 'X', qty: '' },
  ]);
  assert.deepStrictEqual(p.skipped, [3]);
  const r = L.classify_(p.requests, contracts, L.toDate_('2026-11-10'))[0];
  assert.deepStrictEqual([r.item, r.qty, L.fmtDate_(r.needBy), r.program, r.shipFrom, r.taxCode], ['KERC00053', 50, '2027-06-10', '787AB', 'Ocean', '1']);
});

test('구매일정 막대: 예시·사용자 값·빈 줄·범위 보정', () => {
  assert.deepStrictEqual(L.normSchedule_(null), L.SCHEDULE_EXAMPLE);
  assert.deepStrictEqual(L.normSchedule_([{ start: 2, len: 5 }, { start: 20, len: 9 }, { start: -3, len: 2 }, { start: 4, len: 0 }]),
    [{ start: 2, len: 5 }, { start: 20, len: 4 }, { start: 0, len: 2 }, { start: 0, len: 0 }, { start: 0, len: 0 }]);
  const lines = [{ item: 'A', qty: 1, supplier: 'S', cur: 'USD', price: 1, priceMode: 'LTA', shipFrom: 'Air', leadtime: '1wks' }];
  const ops = L.buildPurchasePlan_(lines, ['USD'], { USD: 1 }, L.toDate_('2026-11-10'), [{ start: 2, len: 3 }, { start: 0, len: 0 }]);
  const row6 = ops.filter(o => o.op === 'bg' && o.s === '구매일정' && o.r === 6);
  assert.strictEqual(row6.length, 24);
  assert.deepStrictEqual(row6.filter(o => o.color !== '#ffffff').map(o => o.c), [7, 8, 9]);
  assert.strictEqual(ops.filter(o => o.op === 'bg' && o.s === '구매일정' && o.r === 7 && o.color !== '#ffffff').length, 0);
  const lt = ops.filter(o => o.op === 'set' && o.s === '구매일정' && o.c === 4).map(o => o.v);
  assert.deepStrictEqual(lt, ['1.5M', '', '', '', '']);
  // 현 재고+Open PO 없음 (신규 자재): 막대 없이 L/T 칸에 -
  const ops2 = L.buildPurchasePlan_(lines, ['USD'], { USD: 1 }, L.toDate_('2026-11-10'), { months: 12, bars: [{ start: 0, len: 0, none: true }, { start: 0, len: 4 }] });
  assert.deepStrictEqual(ops2.filter(o => o.op === 'set' && o.s === '구매일정' && o.c === 4).map(o => o.v), ['-', '2.0M', '', '', '']);
  assert.strictEqual(ops2.filter(o => o.op === 'bg' && o.s === '구매일정' && o.r === 6 && o.color !== '#ffffff').length, 0);
});

test('SPOT 등록 행은 계약으로 보지 않는다', () => {
  const c = L.parseContracts_([
    ['Item', '계약 구분', '업체명', '단가', 'CUR', '계약시작', '계약종료', 'Description'],
    ['S1', 'SPOT', 'ACME', '', '', '', '', 'SPOT ONLY'],
    ['S2', 'SPOT', 'ACME', '', '', '', '', 'X'],
    ['S2', 'LTA', 'PPG', 5, 'USD', '2026-01-01', '2028-12-31', 'X'],
  ]);
  const r = L.classify_(L.parseRequest_('S1 1 2027-01-01\nS2 1 2027-01-01\nNEW 1 2027-01-01').requests, c, L.toDate_('2026-11-10'));
  assert.deepStrictEqual(r.map(x => [x.status, x.registered]), [['Spot', true], ['계약', true], ['Spot', false]]);
  assert.strictEqual(r[0].reason, 'Spot 자재 · DB 단가 없음');
  assert.deepStrictEqual(r.map(x => x.route), ['rfq', 'contract', 'rfq']);
  assert.strictEqual(r[0].desc, 'SPOT ONLY');
  assert.deepStrictEqual(r[1].candidates.map(x => x.supplier), ['PPG']);
});

test('신규 자재 등록 검사와 행 만들기', () => {
  const c = L.parseContracts_([
    ['Item', '계약 구분', '업체명', '단가', 'CUR', '계약시작', '계약종료'],
    ['A1', 'LTA', 'PPG', 1, 'USD', '2026-01-01', '2026-12-31'],
  ]);
  // SPOT: Item·구분 + UOM · Description (Type 열이 있으면 Type 도)
  let v = L.validateNewItem_({ item: ' new-1 42l ', priceMode: 'spot', desc: 'SEAL', uom: 'EA' }, c);
  assert.deepStrictEqual(v.errors, []);
  assert.strictEqual(v.rec.item, 'NEW-1 42L');
  // LTA: 필수값 누락
  v = L.validateNewItem_({ item: 'B1', priceMode: 'LTA' }, c);
  assert.strictEqual(v.errors.length, 4);
  // LTA: 기간 겹침
  v = L.validateNewItem_({ item: 'A1', priceMode: 'LTA', supplier: 'ppg', price: '2', cur: 'usd', start: '2026-06-01', end: '2027-05-31' }, c);
  assert.match(v.errors[0], /겹치는 계약.*2행/);
  // 다음 해 계약은 가능, 값 정리
  v = L.validateNewItem_({ item: 'A1', priceMode: 'LTA', supplier: 'PPG', price: '1,234.5', cur: 'usd', start: '2027-01-01', end: '2027-12-31', moq: '6,000', 'x:비고2': ' memo ' }, c);
  assert.deepStrictEqual(v.errors, []);
  assert.deepStrictEqual([v.rec.price, v.rec.cur, v.rec.moq, L.fmtDate_(v.rec.start)], [1234.5, 'USD', 6000, '2027-01-01']);
  const headers = ['', 'Item', '계약 구분', '업체명', '단가', 'CUR', '계약시작', '계약종료', 'MOQ', 'Lead Time', 'Ship Form', '비고2'];
  const row = L.newItemRow_(headers, v.rec);
  assert.deepStrictEqual(row.slice(0, 6), ['', 'A1', 'LTA', 'PPG', 1234.5, 'USD']);
  assert.strictEqual(row[11], 'memo');
  assert.deepStrictEqual(headers.map(L.keyForHeader_).slice(1), ['item', 'priceMode', 'supplier', 'price', 'cur', 'start', 'end', 'moq', 'leadtime', 'shipFrom', 'x:비고2']);
});

test('구매내역서 파일 이름: 작업자 입력 우선, 비우면 자동', () => {
  const base = L.toDate_('2026-11-10');
  assert.strictEqual(L.purchaseFileName_('', base, ['Syensqo', 'AKZO']), '261110 구매내역서_Syensqo_AKZO');
  assert.strictEqual(L.purchaseFileName_('  보잉 화공자재\n LTA 품의  ', base, ['AKZO']), '보잉 화공자재 LTA 품의');
  assert.strictEqual(L.purchaseFileName_('x'.repeat(200), base, []).length, 150);
});

test('사업부 담당 확인: 담당자·제목, 확인 날짜는 비워 둠', () => {
  const lines = [{ item: 'A', qty: 1, supplier: 'S', cur: 'USD', price: 1, priceMode: 'LTA', shipFrom: 'Air', leadtime: '1wks', shelfLife: '12MM' }];
  const ops = L.buildPurchasePlan_(lines, ['USD'], { USD: 1 }, L.toDate_('2026-11-10'), null, { title: '보잉 LTA 품의', confirmer: ' 김정환   차장 ' });
  const c = ops.filter(o => o.s === '사업부 담당 확인');
  assert.deepStrictEqual(c.filter(o => o.op === 'set').map(o => [o.r, o.c, o.v]), [[2, 1, '김정환 차장'], [1, 2, '구매내역서 제목'], [2, 2, '보잉 LTA 품의']]);
  assert.deepStrictEqual(c.filter(o => o.op === 'bg').map(o => o.c), [3]);
  // Shelf Life는 구매세부내역 O열(15)
  assert.ok(ops.some(o => o.op === 'set' && o.s === '구매세부내역' && o.c === 15 && o.v === '12MM'));
  // 담당자 비우면 A2도 노란 칸
  const ops2 = L.buildPurchasePlan_(lines, ['USD'], { USD: 1 }, L.toDate_('2026-11-10'), null, { title: 't' });
  assert.deepStrictEqual(ops2.filter(o => o.s === '사업부 담당 확인' && o.op === 'bg').map(o => o.c), [1, 3]);
  assert.ok(L.isPersonFormat_('김정환 차장') && L.isPersonFormat_('남궁민수 대리') && !L.isPersonFormat_('김정환') && !L.isPersonFormat_('차장 김정환 님'));
});

test('uniq_ · itemIndex_', () => {
  assert.deepStrictEqual(L.uniq_(['b', 'a', 'b', '', null, 'a', 'c']), ['b', 'a', 'c']);
  const c = L.parseContracts_([
    ['Item', '계약 구분', '업체명', 'Ship Form', 'Shelf Life', 'Description'],
    ['B2', 'spot', 'X', '', '', ''], ['A1', 'LTA', 'PPG', 'Air', '', 'PRIMER'], ['A1', '3PP', 'Q', 'Ocean', '6+3(DOP)', 'P2'], ['B2', 'LTA', 'Y', '', '', 'SEAL'],
  ]);
  assert.deepStrictEqual(L.itemIndex_(c), [['A1', 'PRIMER', 'Air', 'LTA/3PP', '6+3(DOP)'], ['B2', 'SEAL', '', 'SPOT/LTA', '']]);
});

test('구매일정 E~AB열 너비 23px', () => {
  const lines = [{ item: 'A', qty: 1, supplier: 'S', cur: 'USD', price: 1, priceMode: 'LTA' }];
  const w = L.buildPurchasePlan_(lines, ['USD'], { USD: 1 }, L.toDate_('2026-11-10')).filter(o => o.op === 'width' && o.s === '구매일정');
  assert.deepStrictEqual(w.map(o => o.c), Array.from({ length: 24 }, (_, i) => 5 + i));
  assert.ok(w.every(o => o.s === '구매일정' && o.px === 23));
});

test('드라이브 폴더 주소 → ID', () => {
  const id = '1AbCdEfGhIjKlMnOpQrStUvWxYz012345';
  assert.strictEqual(L.parseFolderId_('https://drive.google.com/drive/folders/' + id + '?usp=sharing'), id);
  assert.strictEqual(L.parseFolderId_('https://drive.google.com/drive/u/1/folders/' + id), id);
  assert.strictEqual(L.parseFolderId_('https://drive.google.com/open?id=' + id), id);
  assert.strictEqual(L.parseFolderId_('  ' + id + ' '), id);
  assert.strictEqual(L.parseFolderId_(''), '');
  assert.strictEqual(L.parseFolderId_('내 폴더'), '');
});

test('입력용 시트: 열 순서가 웹앱 표와 같고, 머리글 줄을 알아본다', () => {
  assert.deepStrictEqual(L.INPUT_SHEET.COLUMNS.map(c => c[0]), ['Item', '수량', 'Need-by', 'Program', 'Shelf Life', 'Ship', 'Tax']);
  assert.ok(L.isInputHeader_(['Item', '수량']) && L.isInputHeader_([' item ']) && !L.isInputHeader_(['KERC00053', '50']));
});

test('Spot 세분화: DB 단가 있는 Spot은 spotPriced, 없으면 rfq (Airtech 형식)', () => {
  const c = L.parseContracts_([
    ['', 'Item', '계약 구분', '업체명', '단가', 'CUR', '계약시작', '계약종료', 'MOQ', 'UOM', 'Lead Time', 'Ship Form', 'Material', 'Shelf-Life', 'QPL', 'Description'],
    [1, 'KERN00286-003', 'Spot', 'Airtech', 462, 'USD', '2025-01-01', '2027-12-31', 'Min 28, Multi 2', 'RL', '6~8wks', '', 'Nylon Film', '12MM', 'Airtech', 'NYLON FILM 2MIL'],
    [2, 'KERN00286-004', 'Spot', 'Airtech', 463, 'USD', '2025-01-01', '2027-12-31', '-', 'RL', '1~2wks', '', 'Nylon Film', '', 'Airtech', 'NYLON FILM 2MIL 54'],
    [3, 'MS20995C20', 'Spot', '', '', '', '', '', '', 'RL', '', '', 'Safety Wire', '', 'MALIN Co / GERARD DANIEL', 'Safety Wire'],
  ]);
  assert.deepStrictEqual([c[0].shelfLife, c[0].qpl, c[2].qpl], ['12MM', 'Airtech', 'MALIN Co / GERARD DANIEL']);
  const today = L.toDate_('2026-11-10');
  const r = L.classify_(L.parseRows_([
    { item: 'KERN00286-003', qty: 30, needBy: '2027-06-10' },
    { item: 'KERN00286-004', qty: 1, needBy: '2028-02-01' },   // 단가 기간 지남
    { item: 'MS20995C20', qty: 3, needBy: '2027-01-15' },       // DB에 있지만 단가 없음
    { item: 'NEW-1', qty: 1, needBy: '2027-01-15' },            // DB에 없음
    { item: 'KERN00286-004', qty: 5, needBy: '2027-03-01' },
  ]).requests, c, today);
  assert.deepStrictEqual(r.map(x => [x.status, x.route]), [['Spot', 'spotPriced'], ['Spot', 'rfq'], ['Spot', 'rfq'], ['Spot', 'rfq'], ['Spot', 'spotPriced']]);
  assert.strictEqual(r[0].candidates[0].price, 462);
  assert.deepStrictEqual(r[0].warnings, []);                  // 30개: Min 28, Multi 2 를 만족, 리드타임 충분
  assert.match(r[1].reason, /단가 기간 지남/);
  assert.deepStrictEqual([r[2].reason, r[2].qpl, r[2].uom], ['Spot 자재 · DB 단가 없음', 'MALIN Co / GERARD DANIEL', 'RL']);
  assert.strictEqual(r[3].reason, '계약 없음 · DB 미등록 자재');
});

test('MOQ 읽기: 숫자 = 최소, Min x = 최소, Multi x = x개 단위', () => {
  assert.deepStrictEqual(L.parseMoq_('Min 28, Multi 2'), { min: 28, multi: 2 });
  assert.deepStrictEqual(L.parseMoq_('Min 8'), { min: 8, multi: 0 });
  assert.deepStrictEqual(L.parseMoq_('Multi 16'), { min: 0, multi: 16 });
  assert.deepStrictEqual(L.parseMoq_(6000), { min: 6000, multi: 0 });
  assert.deepStrictEqual(L.parseMoq_('12,500'), { min: 12500, multi: 0 });
  assert.deepStrictEqual(L.parseMoq_('Min 819, Multi 819'), { min: 819, multi: 819 });
  for (const v of ['-', '없음', '', null]) assert.deepStrictEqual(L.parseMoq_(v), { min: 0, multi: 0 });
  assert.strictEqual(L.moqWarning_(25, 'Min 28, Multi 2'), '수량 25 → MOQ(최소 28, 2개 단위) · 28개로 주문');
  assert.strictEqual(L.moqWarning_(31, 'Min 28, Multi 2'), '수량 31 → MOQ(최소 28, 2개 단위) · 32개로 주문');
  assert.strictEqual(L.moqWarning_(30, 'Min 28, Multi 2'), '');
  assert.strictEqual(L.moqWarning_(20, 'Multi 16'), '수량 20 → MOQ(16개 단위) · 32개로 주문');
  assert.strictEqual(L.moqWarning_(900, 'Min 819, Multi 819'), '수량 900 → MOQ(최소 819, 819개 단위) · 1638개로 주문');
  assert.strictEqual(L.moqWarning_(5, '-'), '');
});

test('견적요청서 제목', () => {
  const base = L.toDate_('2026-11-10');
  assert.strictEqual(L.rfqTitle_(base, 'Boeing', 'Chemical', undefined, '2026-11-20'), '[KE] RFQ // 261110 Boeing Chemical Material Spot (due 11/20)');
  assert.strictEqual(L.rfqTitle_(base, '', ' Safety  wire ', 'Spot material', '2026-11-09'), '[KE] RFQ // 261110 Safety wire Spot material (due 11/9)');
  assert.strictEqual(L.rfqTitle_(base, '', '', '', ''), '[KE] RFQ // 261110');
});

test('견적요청서 월 칸: 첫 달부터 12개월', () => {
  const base = L.toDate_('2026-11-10');
  assert.deepStrictEqual(L.rfqMonth_(base, L.toDate_('2026-11-30')), { k: 0, note: '' });
  assert.deepStrictEqual(L.rfqMonth_(base, L.toDate_('2027-06-10')), { k: 7, note: '' });
  assert.strictEqual(L.rfqMonth_(base, L.toDate_('2027-10-31')).k, 11);
  assert.match(L.rfqMonth_(base, L.toDate_('2027-11-01')).note, /12개월 넘게 뒤/);
  assert.match(L.rfqMonth_(base, L.toDate_('2026-10-01')).note, /이전/);
});

test('견적요청서 작성 계획', () => {
  const base = L.toDate_('2026-11-10');
  const ops = L.buildRfqPlan_([
    { item: 'MS20995C20', registered: false, name: 'MS20995C20', desc: 'Safety Wire', qpl: 'MALIN Co', uom: 'RL', qty: 3, needBy: L.toDate_('2027-01-15') },
    { item: 'KERC00016', registered: true, name: 'PR-1776', desc: 'PRIMER', qpl: 'PPG', uom: 'KT', remark: '', qty: 5, needBy: L.toDate_('2027-03-01') },
  ], base);
  const get = (r, c) => (ops.filter(o => o.op === 'set' && o.r === r && o.c === c).pop() || {}).v;
  // 월 칸은 가장 이른 Need-by(2027-01-15) 달부터 12개월
  assert.deepStrictEqual(get(2, 9), { date: '2027-01-01' });
  assert.deepStrictEqual(get(2, 20), { date: '2027-12-01' });
  assert.deepStrictEqual([get(3, 3), get(3, 4), get(3, 8), get(3, 9), get(3, 21)], ['TBD', 'MS20995C20', 'MFG COC/TR', 3, '=SUM(I3:T3)']);
  assert.deepStrictEqual([get(4, 2), get(4, 3), get(4, 8), get(4, 11), get(4, 9)], [2, 'KERC00016', '', 5, '']);
  assert.deepStrictEqual(ops.filter(o => o.op === 'rowFmt').map(o => [o.fr, o.r]), [[3, 4]]);
  assert.deepStrictEqual(ops.filter(o => o.op === 'width').map(o => [o.c, o.px]), Array.from({ length: 12 }, (_, i) => [9 + i, 64]).concat([[21, 80], [8, 110]]));
});

test('견적요청 메일 본문', () => {
  const m = L.rfqEmail_([{ name: 'LOCTITE EA 9837.1', desc: 'BMS 8-341 Type III <A&B>', qpl: 'Henkel', uom: 'EA', qty: 20000, needBy: '' }], '11/20', '<b>김민형 사원</b>');
  assert.match(m.html, /as you can find in the below due 11\/20\./);
  assert.match(m.html, /LOCTITE EA 9837\.1/);
  assert.match(m.html, /&lt;A&amp;B&gt;/);
  assert.match(m.html, />20,000</);
  assert.match(m.html, />ASAP</);
  assert.match(m.html, /MFG COC\/TR/);
  assert.ok(m.html.indexOf('Thank you') < m.html.indexOf('김민형'));
  assert.match(m.text, /1\. TBD \| LOCTITE EA 9837\.1 \| BMS 8-341/);   // Item code 없으면 KE No TBD
  // KE No: L/I 다음 칸 (등록 자재는 Item code, 미등록은 TBD)
  const k = L.rfqEmail_([{ item: 'KERC02112', registered: true, name: 'DAPCO 2100', qty: 10, needBy: '2026-12-01' }, { item: 'MS20995C20', registered: false, name: 'MS20995C20', qty: 3 }], '11/20', '');
  assert.ok(k.html.indexOf('>KE No<') > k.html.indexOf('>L/I<') && k.html.indexOf('>KE No<') < k.html.indexOf('>Product Name<'));
  assert.match(k.html, />KERC02112</);
  assert.match(k.text, /1\. KERC02112 \| DAPCO 2100/);
  assert.match(k.text, /2\. TBD \| MS20995C20/);
});

test('Spot 견적 구매내역서 계획: 업체 수만큼 줄·비교 칸, 선정 체크, NO BID, 요약 순서 수식', () => {
  const base = L.toDate_('2026-11-10');
  const items = [
    { item: 'KERN00278-001', desc: 'FEP FILM 2MIL', material: 'FEP Film', qpl: 'Airtech', uom: 'RL', qty: 64, needBy: L.toDate_('2027-05-10'), program: '공통 / 18M DOS', taxCode: 'V1',
      prev: { year: 2026, qty: 24, cur: 'usd', price: 964.19 },
      quotes: { Airtech: { sel: true, review: 'Sole source', qty: 64, mfg: 'A4000V', uom: 'RL', price: 1, cur: 'usd', lt: '4~6' }, Hexcel: { price: 'no bid' } } },
    { item: 'MS20995C20', desc: 'Safety Wire', uom: 'RL', qty: 3, needBy: L.toDate_('2027-01-15'), program: '', quotes: {} },
  ];
  const vendorInfo = L.vendorInfo_([['', '업체명', '이메일', 'SUPPLIER', 'SITE'], ['', 'Airtech', 'a@x.com', 'AIRTECH INTERNATIONAL INC', 'HUNTINGTON BEACH'], ['', 'Hexcel', 'h@x.com', 'HEXCEL CORP', '']]);
  const ops = L.buildSpotPlan_(items, ['Airtech', 'Hexcel', '3M'], { USD: 1355.6, EUR: 1740.98 }, base, null, { title: 'T', confirmer: '안성미 과장', vendorInfo });
  const get = (s, r, c) => (ops.filter(o => o.op === 'set' && o.s === s && o.r === r && o.c === c).pop() || {}).v;
  // 견적종합: 품목 2 × 업체 3 = 6줄 (5~10행)
  assert.deepStrictEqual([5, 6, 7, 8, 9, 10].map(r => get('견적종합', r, 30)), ['Airtech', 'Hexcel', '3M', 'Airtech', 'Hexcel', '3M']);
  assert.deepStrictEqual([get('견적종합', 5, 1), get('견적종합', 5, 2), get('견적종합', 6, 1)], [true, 'Sole source', false]);
  assert.deepStrictEqual([get('견적종합', 5, 34), get('견적종합', 5, 35), get('견적종합', 6, 34)], [1, 'USD', 'NO BID']);
  // 월 칸은 가장 이른 Need-by(2027-01) 달부터: 2027-01 → L열, 2027-05 → P열
  assert.deepStrictEqual(get('견적종합', 3, 12), { date: '2027-01-01' });
  assert.strictEqual(get('견적종합', 5, 16), 64);
  assert.strictEqual(get('견적종합', 8, 12), 3);
  assert.strictEqual(get('견적종합', 5, 29), '=IF(AB5="", "", COUNTIFS($E$5:$E$10, E5, $AB$5:$AB$10, "<"&AB5)+1)');   // 같은 품목 안 순위
  assert.match(get('견적종합', 5, 28), /IF\(AI5="SGD", AE5\*AH5\*\$AU\$2/);
  assert.deepStrictEqual(ops.filter(o => o.op === 'checkbox').map(o => [o.r1, o.r2]), [[5, 10]]);
  assert.deepStrictEqual(ops.filter(o => o.op === 'cf' && o.s === '견적종합').map(o => [o.formula, o.bg, o.r2, o.c1, o.c2]),
    [['=$A5=TRUE', '#ffff00', 10, 1, 42], ['=$AH5="NO BID"', '#d9d9d9', 10, 1, 42], ['=$A5=TRUE', '#ffff00', 10, 48, 49], ['=$AH5="NO BID"', '#d9d9d9', 10, 48, 49]]);
  // 구매내역서 X 수량 칸 색: 줄마다 MOQ 미달(주황) · 소요제기 수량과 다름(빨강, 우선)
  const dcf = ops.filter(o => o.op === 'cf' && o.s === '구매내역서');
  assert.deepStrictEqual(dcf.map(o => [o.r1, o.c1, o.bg]), [[11, 24, '#fce4d6'], [11, 24, '#fde4e1'], [12, 24, '#fce4d6'], [12, 24, '#fde4e1']]);
  assert.strictEqual(dcf[1].formula, '=AND(ISNUMBER(IFERROR(VALUE($Q11&""), "")), IFERROR(VALUE($Q11&""), "")<>64)');
  assert.ok(dcf[0].formula.includes('INDIRECT("\'견적종합\'!AK:AK"), MATCH(TRUE&$A11, INDIRECT("\'견적종합\'!D:D"), 0)'));
  // 견적종합 AM Need-by 구분 (견적이 있는 줄만) · 고를 수 있는 목록
  assert.deepStrictEqual([get('견적종합', 5, 39), get('견적종합', 6, 39), get('견적종합', 5, 40)], ['소요제기와 동일', undefined, undefined]);
  assert.deepStrictEqual(ops.filter(o => o.op === 'list' && o.s === '견적종합').map(o => [o.c, o.items.join('/')]), [[39, '소요제기와 동일/L/T 고려하여 Need-by 조정']]);
  // 견적종합 AV·AW: 업체정보 탭 SUPPLIER·SITE (업체마다)
  assert.deepStrictEqual([get('견적종합', 5, 48), get('견적종합', 5, 49), get('견적종합', 6, 48), get('견적종합', 6, 49), get('견적종합', 7, 48)],
    ['AIRTECH INTERNATIONAL INC', 'HUNTINGTON BEACH', 'HEXCEL CORP', undefined, undefined]);
  // 구매내역서 선정 결과 뒤: W Need-by · X 수량 · Y UOM(선정 업체) · Z Tax Code · AA SUPPLIER · AB SITE, 비교 칸은 AC 부터 3개 업체(AC~AN)만 남기고 AO부터 지움
  // W Need-by · X 수량: 조정이면 AN 날짜 · 소요제기 수량 합계, 아니면 소요제기 Need-by · 수량
  const adj11 = 'IFERROR(AND(INDEX(\'견적종합\'!$AM:$AM, MATCH(TRUE&$A11, \'견적종합\'!$D:$D, 0))="L/T 고려하여 Need-by 조정", ISNUMBER(INDEX(\'견적종합\'!$AN:$AN, MATCH(TRUE&$A11, \'견적종합\'!$D:$D, 0)))), FALSE)';
  assert.strictEqual(get('구매내역서', 11, 23), '=IF(' + adj11 + ', TEXT(INDEX(\'견적종합\'!$AN:$AN, MATCH(TRUE&$A11, \'견적종합\'!$D:$D, 0)), "yyyy-mm-dd"), "2027-05-10")');
  assert.strictEqual(get('구매내역서', 11, 24), 64);
  assert.strictEqual(get('구매내역서', 11, 25), "=IFERROR(INDEX('견적종합'!$AG:$AG, MATCH(TRUE&$A11, '견적종합'!$D:$D, 0))&\"\", \"\")");
  assert.strictEqual(get('구매내역서', 11, 26), 'V1');
  assert.strictEqual(get('구매내역서', 12, 26), undefined);       // Tax Code 없으면 빈칸
  assert.strictEqual(get('구매내역서', 11, 27), "=IFERROR(INDEX('견적종합'!$AV:$AV, MATCH(TRUE&$A11, '견적종합'!$D:$D, 0))&\"\", \"\")");
  assert.strictEqual(get('구매내역서', 11, 28), "=IFERROR(INDEX('견적종합'!$AW:$AW, MATCH(TRUE&$A11, '견적종합'!$D:$D, 0))&\"\", \"\")");
  assert.deepStrictEqual([get('구매내역서', 8, 29), get('구매내역서', 8, 33), get('구매내역서', 8, 37)], ['Airtech', 'Hexcel', '3M']);
  assert.deepStrictEqual(ops.filter(o => o.op === 'deleteCols').map(o => [o.c, o.n]), [[41, 68]]);
  assert.ok(!ops.some(o => o.op === 'width' && o.s === '구매내역서'));     // 열 너비는 템플릿이 정함
  assert.strictEqual(get('구매내역서', 11, 2), "=IFERROR(INDEX('견적종합'!$F:$F, MATCH($A11, '견적종합'!$E:$E, 0)), \"\")");
  assert.strictEqual(get('구매내역서', 11, 16), "=IFERROR(INDEX('견적종합'!$AD:$AD, MATCH(TRUE&$A11, '견적종합'!$D:$D, 0))&\"\", \"미정\")");
  assert.strictEqual(get('구매내역서', 11, 29), "=IFERROR(INDEX('견적종합'!$AH:$AH, MATCH($A11&AC$8, '견적종합'!$C:$C, 0)), \"\")");
  // 같은 자재가 여러 줄이어도 줄마다: 견적종합 찾기 키는 L/I, 전체구매요약은 그 줄(L열)을 바로
  assert.deepStrictEqual([get('견적종합', 5, 3), get('견적종합', 5, 4)], ['=E5&AD5', '=A5&E5']);
  assert.strictEqual(get('전체구매요약', 5, 5), "=INDEX('구매내역서'!$B:$V, $L5, E$2)");
  assert.deepStrictEqual([6, 7, 8, 9].map(c => get('구매내역서', 11, c)), [2026, 24, 'USD', 964.19]);
  assert.strictEqual(get('구매내역서', 12, 14), undefined);       // Program 비면 노란 칸
  assert.ok(ops.some(o => o.op === 'bg' && o.s === '구매내역서' && o.r === 12 && o.c === 14));
  // 견적에 나온 통화(USD)만: 환율 칸 P(USD)만, JPY·EUR·SGD 는 비움
  assert.deepStrictEqual([2, 3].map(r => [16, 17, 18, 19].map(c => get('구매내역서', r, c))), [['USD', '', '', ''], [1355.6, '', '', '']]);
  assert.deepStrictEqual([2, 3, 4].map(r => get('구매내역서', r, 12)), ['USD', '', '']);
  assert.strictEqual(get('구매내역서', 7, 13), '=M2*$P$3');
  assert.deepStrictEqual([get('견적종합', 1, 44), get('견적종합', 1, 46), get('견적종합', 2, 46)], ['USD', '', '']);
  // 전체구매요약: K열 L/I → L=K+10 → 구매내역서 행
  assert.deepStrictEqual([get('전체구매요약', 5, 11), get('전체구매요약', 5, 12), get('전체구매요약', 6, 12)], [1, '=K5+10', '=K6+10']);
  assert.strictEqual(get('전체구매요약', 7, 3), 'CUR 별 합계');
  // CUR 별 합계: 견적종합에 나온 통화(USD)만, 총 합계·적용환율도 그 통화만
  assert.deepStrictEqual([7, 8].map(r => get('전체구매요약', r, 8)), ['USD', undefined]);
  assert.strictEqual(get('전체구매요약', 8, 3), '총 합계 (KRW 표기)');
  assert.strictEqual(get('전체구매요약', 8, 9), "=I7*'구매내역서'!$P$3");
  assert.match(get('전체구매요약', 9, 3), /USD "&TEXT\('구매내역서'!\$P\$3,"#,##0\.00"\)$/);
  assert.ok(!/EUR|JPY|SGD/.test(get('전체구매요약', 9, 3)));
  // 테두리: 견적종합 X~AN, 구매내역서 표 전체 (업체 3곳 → V+12 = AH 까지)
  assert.deepStrictEqual(ops.filter(o => o.op === 'border').map(o => [o.s, o.r1, o.c1, o.r2, o.c2, o.edge || '']),
    [['견적종합', 5, 24, 10, 42, ''], ['견적종합', 5, 24, 10, 24, 'left'], ['견적종합', 5, 48, 10, 49, ''], ['구매내역서', 11, 1, 12, 40, '']]);
  // 사업부 담당 확인 · 구매일정도 들어감
  assert.strictEqual(get('사업부 담당 확인', 2, 1), '안성미 과장');
  assert.ok(ops.some(o => o.s === '구매일정' && o.op === 'width'));
  assert.throws(() => L.buildSpotPlan_(items, [], {}, base), /업체가 없습니다/);
});

test('업체정보 탭 읽기 (머리글 위치 자동, 한 업체 여러 줄) · "-" 는 빈칸', () => {
  const v = L.parseVendors_([[null, null, null], [null, '업체명', '이메일'], [null, 'OMI', 'a@omi.com'], [null, 'OMI', 'b@omi.com; a@omi.com'], [null, '3M', '잘못된주소'], [null, 'PPG', 'p@ppg.com']]);
  assert.deepStrictEqual(v.map(x => ({ name: x.name, emails: x.emails })), [{ name: 'OMI', emails: ['a@omi.com', 'b@omi.com'] }, { name: 'PPG', emails: ['p@ppg.com'] }]);
  const c = L.parseContracts_([['Item', '계약 구분', '업체명', '단가', 'CUR', '계약시작', '계약종료', 'Ship Form', 'QPL'], ['K1', 'Spot', '-', '-', '-', '-', '-', '-', 'MOMENTIVE_NY']]);
  assert.deepStrictEqual([c[0].supplier, c[0].price, c[0].cur, c[0].start, c[0].shipFrom, c[0].qpl], ['', null, '', null, '', 'MOMENTIVE_NY']);
  const r = L.classify_(L.parseRequest_('K1 5 2027-01-01').requests, c, L.toDate_('2026-11-10'))[0];
  assert.deepStrictEqual([r.route, r.qpl], ['rfq', 'MOMENTIVE_NY']);
});

test('회신 없음 업체는 견적종합에 NO BID · "회신 없음" 으로', () => {
  const ops = L.buildSpotPlan_([{ item: 'A', qty: 5, uom: 'EA', needBy: L.toDate_('2027-01-10'), quotes: { C: { noReply: true, qty: '5', uom: 'EA', price: '12' } } }], ['C'], {}, L.toDate_('2026-11-10'));
  const get = (r, c) => (ops.filter(o => o.op === 'set' && o.s === '견적종합' && o.r === r && o.c === c).pop() || {}).v;
  assert.deepStrictEqual([get(5, 34), get(5, 42), get(5, 31)], ['NO BID', '회신 없음', 5]);
});

test('같은 자재는 Need-by 가 달라도 견적요청서 한 줄, 해당 월 칸마다 수량', () => {
  const rows = [
    { item: 'KERN00534-001', name: 'PC938', qty: 244, needBy: '2027-09-10', program: '787' },
    { item: 'KERN00718-001', name: 'EDDING 751', qty: 360, needBy: '2027-05-01' },
    { item: 'kern00534-001', name: 'PC938', qty: 244, needBy: '2027-03-15', program: '737' },
    { item: 'KERN00534-001', name: 'PC938', qty: 10, needBy: '2027-03-30' }];
  const m = L.mergeRfqItems_(rows);
  assert.strictEqual(m.length, 2);
  assert.strictEqual(m[0].item, 'KERN00534-001');
  assert.strictEqual(m[0].qty, 498);
  assert.strictEqual(m[0].needBy, '2027-03-15');               // 가장 이른 날
  assert.deepStrictEqual(m[0].parts.map(p => p.needBy), ['2027-03-15', '2027-03-30', '2027-09-10']);
  assert.strictEqual(m[0].program, '737, 787');
  assert.strictEqual(L.mergeRfqItems_(m).length, 2);            // 다시 합쳐도 그대로
  assert.strictEqual(L.mergeRfqItems_(m)[0].qty, 498);

  const base = L.toDate_('2026-11-10');
  const ops = L.buildRfqPlan_(m, base);
  const cell = (r, c) => ops.filter(o => o.op === 'set' && o.r === r && o.c === c).pop();
  const M0 = L.RFQ.C.M0;
  // 첫 달 = 가장 이른 Need-by 2027-03
  assert.deepStrictEqual(cell(2, M0).v, { date: '2027-03-01' });
  assert.strictEqual(cell(3, M0).v, 254);                       // 2027-03: 244 + 10
  assert.strictEqual(cell(3, M0 + 6).v, 244);                   // 2027-09
  assert.strictEqual(cell(3, M0 + 1).v, '');
  assert.strictEqual(cell(4, M0 + 2).v, 360);                   // 2027-05
  assert.strictEqual(cell(4, L.RFQ.C.LI).v, 2);                 // L/I 1, 2 …

  const mail = L.rfqEmail_(m, '11/18', '');
  assert.match(mail.html, /2027-03-15 \(244\)<br>2027-03-30 \(10\)<br>2027-09-10 \(244\)/);
  assert.match(mail.html, />498</);
  assert.match(mail.text, /\| 498 \| 2027-03-15 \(244\), 2027-03-30 \(10\), 2027-09-10 \(244\)/);

  const sp = L.buildSpotPlan_([Object.assign({ quotes: {} }, m[0])], ['A'], {}, base);
  const q = (c) => sp.filter(o => o.op === 'set' && o.s === L.SPOT.QUOTE && o.r === 5 && o.c === c).pop();
  assert.strictEqual(q(L.SPOT.Q_M0).v, 254);
  assert.strictEqual(q(L.SPOT.Q_M0 + 6).v, 244);
});

test('예전 기록(parts 없음)은 Need-by 한 건으로', () => {
  const ps = L.rfqParts_({ qty: '1,200', needBy: '2027-01-05' });
  assert.strictEqual(ps.length, 1);
  assert.strictEqual(ps[0].qty, 1200);
  assert.strictEqual(L.fmtDate_(ps[0].needBy), '2027-01-05');
});

test('로그인 유지 시간 4시간', () => {
  const t = Date.now();
  assert.strictEqual(L.SESSION_HOURS, 4);
  assert.ok(L.sessionValid_(t - 3.9 * 3600000, t));
  assert.ok(!L.sessionValid_(t - 4 * 3600000, t));
  assert.ok(!L.sessionValid_(0, t));
  assert.ok(L.isEmail_(' A.b@ke.co.kr ') && !L.isEmail_('ab@') && !L.isEmail_('a b@x.com'));
});

test('견적요청서 템플릿 2 (목록형): Need-by 마다 한 줄, 같은 자재도 다음 줄', () => {
  const items = [
    { item: 'KERN00534-001', registered: true, name: 'PC938', desc: 'MARKING PENCIL', qpl: 'Newell', uom: 'EA', remark: 'COC & TR', qty: 488, needBy: '2027-03-01',
      parts: [{ qty: 244, needBy: '2027-03-01', program: 'AH-64E' }, { qty: 244, needBy: '2027-09-01', program: 'EFAB' }] },
    { item: 'MS20995C20', name: 'MS20995C20', desc: 'Safety Wire', uom: 'RL', qty: 3, needBy: '', program: '787' }];
  const rows = L.splitRfqItems_(items);
  assert.deepStrictEqual(rows.map(r => [r.name, r.qty, r.needBy, r.program]), [['PC938', 244, '2027-03-01', 'AH-64E'], ['PC938', 244, '2027-09-01', 'EFAB'], ['MS20995C20', 3, '', '787']]);
  assert.ok(rows.every(r => !r.parts));
  const ops = L.buildRfq2Plan_(rows);
  const get = (r, c) => (ops.filter(o => o.op === 'set' && o.r === r && o.c === c).pop() || {}).v;
  assert.deepStrictEqual([1, 2, 3, 4, 5, 7, 10, 11, 12, 14].map(c => get(2, c)),
    [1, 'PC938', 'MARKING PENCIL', 244, 'EA', '=IF(ISNUMBER(F2), D2*F2, "")', 'Newell', '2027.03.01', 'COC & TR', 'AH-64E']);
  assert.deepStrictEqual([get(3, 1), get(3, 2), get(3, 11)], [2, 'PC938', '2027.09.01']);
  assert.deepStrictEqual([get(4, 11), get(4, 12), get(4, 6), get(4, 15)], ['ASAP', 'MFG COC/TR', undefined, undefined]);   // U/P·Supplier 는 업체가 적음
  assert.deepStrictEqual(ops.filter(o => o.op === 'rowFmt').map(o => [o.fr, o.r]), [[2, 3], [2, 4]]);
  assert.strictEqual(L.rfq2FileName_(L.toDate_('2026-11-10'), 'HW', 'ywk', 'AH-64E EFAB'), 'RFQ_261110_KE_HW_YWK_AH-64E_EFAB');
  assert.strictEqual(L.rfq2FileName_(L.toDate_('2026-11-10'), ' ', 'YWK', ''), 'RFQ_261110_KE_YWK');
});

// 구글 시트처럼: 서식 복사(fmt·cellFmt·rowFmt) 대상이 병합 칸과 일부만 겹치면 오류
function simulateMerges(ops, initial) {
  const merges = {};
  Object.keys(initial).forEach(s => { merges[s] = initial[s].map(m => Object.assign({}, m)); });
  const list = s => (merges[s] = merges[s] || []);
  const partial = (m, r1, c1, r2, c2) => {
    const inter = !(m.r2 < r1 || m.r1 > r2 || m.c2 < c1 || m.c1 > c2);
    const inside = m.r1 >= r1 && m.r2 <= r2 && m.c1 >= c1 && m.c2 <= c2;
    return inter && !inside;
  };
  ops.forEach((o, i) => {
    if (o.op === 'unmerge') merges[o.s] = list(o.s).filter(m => m.r2 < o.r1 || m.r1 > o.r2 || m.c2 < o.c1 || m.c1 > o.c2);
    else if (o.op === 'merge') list(o.s).push({ r1: o.r1, c1: o.c1, r2: o.r2, c2: o.c2 });
    else if (o.op === 'cellFmt' || o.op === 'fmt' || o.op === 'rowFmt') {
      const c1 = o.op === 'cellFmt' ? o.c : o.c1, c2 = o.op === 'cellFmt' ? o.c : o.c2;
      const bad = list(o.s).find(m => partial(m, o.r, c1, o.r, c2));
      if (bad) throw new Error('op ' + i + ' ' + JSON.stringify(o) + ' 가 병합 ' + JSON.stringify(bad) + ' 와 일부 겹침');
    }
  });
}
const pair = (r, c1, c2) => ({ r1: r, c1, r2: r, c2 });
test('구매일정: 서식 복사가 템플릿 병합 칸과 겹치지 않는다 (계약·Spot 템플릿)', () => {
  const months = []; for (let c = 5; c <= 27; c += 2) months.push(pair(5, c, c + 1));
  // 계약 템플릿: 4행 E4:J4 · K4:Z4, 5행 달마다 2칸 (E5:F5 … AA5:AB5)
  const contract = { 구매일정: [pair(4, 5, 10), pair(4, 11, 26)].concat(months) };
  // Spot 템플릿: 4행 E4:H4 · I4:X4, 5행 E5:F5 … W5:X5 · AA5:AB5
  const spot = { 구매일정: [pair(4, 5, 8), pair(4, 9, 24)].concat(months.filter(m => m.c1 !== 25)) };
  const base = L.toDate_('2026-11-11');
  const ops = L.scheduleConfirmOps_(base, null, {});
  simulateMerges(ops, contract);
  simulateMerges(ops, spot);
  const line = { item: 'A', qty: 1, needBy: L.toDate_('2027-06-10'), supplier: 'AKZO', cur: 'USD', price: 2, priceMode: 'LTA' };
  simulateMerges(L.buildPurchasePlan_([line], ['USD'], { USD: 1350 }, base), contract);
});

test('업체정보 SUPPLIER·SITE 열 (업체명 열이 SUPPLIER 보다 앞)', () => {
  const v = [['', '업체명', '이메일', 'SUPPLIER', 'SITE', 'CONTACT'], ['', 'OMI', 'a@omi.com', 'OMI SPECIALTY PRODUCTS, LLC', 'LA', 'x'], ['', 'OMI', 'b@omi.com', '', '', ''],
    ['', 'GV엔지니어링', 'g@gv.com', 'GV 엔지니어링', 6138159311, '']];
  assert.deepStrictEqual(JSON.parse(JSON.stringify(L.parseVendors_(v), (k, x) => k === 'people' || k === 'cats' ? undefined : x)), [{ name: 'OMI', emails: ['a@omi.com', 'b@omi.com'] }, { name: 'GV엔지니어링', emails: ['g@gv.com'] }]);
  const info = L.vendorInfo_(v);
  assert.deepStrictEqual(JSON.parse(JSON.stringify(L.vendorOf_(info, 'omi'))), { supplier: 'OMI SPECIALTY PRODUCTS, LLC', site: 'LA' });
  assert.deepStrictEqual(JSON.parse(JSON.stringify(L.vendorOf_(info, 'GV 엔지니어링'))), { supplier: 'GV 엔지니어링', site: '6138159311' });
  assert.deepStrictEqual(JSON.parse(JSON.stringify(L.vendorOf_(info, '없는업체'))), { supplier: '', site: '' });
});

test('계약 구매내역서: 같은 자재·같은 계약은 한 줄, Need-by 칸에 날짜(수량)', () => {
  const base = L.toDate_('2026-11-11');
  const c = { item: 'KERC00064', row: 7, supplier: 'AKZO', cur: 'USD', price: 78.49, priceMode: 'LTA', uom: 'KT' };
  const lines = L.mergePurchaseLines_([
    Object.assign({}, c, { qty: 600, needBy: L.toDate_('2027-06-20'), program: '787' }),
    Object.assign({}, c, { item: 'KERC00149', row: 9, supplier: 'Syensqo', price: 39.23, qty: 200, needBy: L.toDate_('2027-03-01') }),
    Object.assign({}, c, { qty: 500, needBy: L.toDate_('2027-05-14'), program: '737' }),
    Object.assign({}, c, { row: 8, price: 80, qty: 10, needBy: L.toDate_('2028-02-01') })]);   // 다른 해 단가 → 따로
  assert.deepStrictEqual(lines.map(l => [l.item, l.qty, l.needs.length, l.program]), [['KERC00064', 1100, 2, '787, 737'], ['KERC00149', 200, 1, ''], ['KERC00064', 10, 1, '']]);
  assert.strictEqual(L.fmtDate_(lines[0].needBy), '2027-05-14');
  lines[0].supplierName = 'AKZO NOBEL'; lines[0].site = 'US';
  const ops = L.buildPurchasePlan_(lines, ['USD'], { USD: 1350 }, base);
  const get = (r, c2) => (ops.filter(o => o.op === 'set' && o.s === '구매세부내역' && o.r === r && o.c === c2).pop() || {}).v;
  assert.deepStrictEqual([get(6, 20), get(6, 21), get(6, 22), get(6, 23)], ['Need-by\nDate', '수량', 'SUPPLIER', 'SITE']);   // USD 만 → 머리글 6행
  assert.deepStrictEqual([get(7, 8), get(7, 20), get(7, 21), get(7, 22), get(7, 23)], [1100, '2027-05-14\n2027-06-20', '500\n600', 'AKZO NOBEL', 'US']);
  assert.deepStrictEqual([get(8, 20), get(8, 21)], [{ date: '2027-03-01' }, 200]);
  assert.ok(ops.some(o => o.op === 'wrap' && o.r === 7 && o.c === 20) && ops.some(o => o.op === 'wrap' && o.r === 7 && o.c === 21));
  assert.ok(ops.some(o => o.op === 'height' && o.s === '구매세부내역' && o.r === 7 && o.pt === 30));
  assert.ok(ops.filter(o => o.op === 'fmt' && o.s === '구매세부내역').every(o => o.c2 === 23));
  // 템플릿 예시 모양은 맨 먼저 지우고 다시 그림
  assert.deepStrictEqual(ops.find(o => o.s === '구매세부내역'), { op: 'clear', s: '구매세부내역', r1: 1, c1: 1, r2: 30, c2: 23 });
  // 수량이 MOQ 보다 적으면 수량 칸 주황
  const m2 = L.buildPurchasePlan_([Object.assign({}, c, { qty: 3, moq: 5, needBy: L.toDate_('2027-01-10') }), Object.assign({}, c, { item: 'B', qty: 9, moq: '5', needBy: L.toDate_('2027-01-10') }), Object.assign({}, c, { item: 'C', qty: 1, moq: '없음', needBy: L.toDate_('2027-01-10') })], ['USD'], { USD: 1 }, base);
  assert.deepStrictEqual(m2.filter(o => o.op === 'bg' && o.c === 21 && o.color === '#fce4d6').map(o => o.r), [7]);
  assert.ok(!ops.some(o => o.op === 'width' && o.s === '구매세부내역'));   // 열 너비는 템플릿이 정함
});

test('하나로 만들기: 계약 품목(fixed)은 견적종합에 계약 업체 한 줄로 미리 선정', () => {
  const base = L.toDate_('2026-11-13');
  const items = [
    { item: 'KERC00064', name: 'PRIMER', desc: 'BMS10-11', uom: 'KT', qty: 1020, needBy: L.toDate_('2027-03-15'), parts: [{ qty: 500, needBy: '2027-03-15' }, { qty: 520, needBy: '2027-04-15' }],
      program: '787', fixed: { vendor: 'AKZO', price: 78.49, cur: 'USD', lt: '10-12wKs', reason: 'LTA' } },
    { item: 'KERN00736-001', name: '88TB0110', uom: 'SH', qty: 1, needBy: L.toDate_('2027-03-01'), quotes: { OMI: { price: 5, cur: 'USD', qty: 1 }, CBOL: { price: 'NO BID' } } }];
  const ops = L.buildSpotPlan_(items, ['OMI', 'CBOL'], { USD: 1350 }, base, null, { vendorInfo: L.vendorInfo_([['업체명', '이메일', 'SUPPLIER'], ['AKZO', 'a@x.com', 'AKZO NOBEL']]) });
  const get = (s2, r, c) => (ops.filter(o => o.op === 'set' && o.s === s2 && o.r === r && o.c === c).pop() || {}).v;
  // 5행: 계약 품목 한 줄 (선정 TRUE, 사유 LTA, AKZO 78.49 USD), 6~7행: 견적 품목 업체 2줄
  assert.deepStrictEqual([1, 2, 5, 30, 31, 34, 35, 38, 39, 48].map(c => get('견적종합', 5, c)), [true, 'LTA', 1, 'AKZO', 1020, 78.49, 'USD', '10-12wKs', '소요제기와 동일', 'AKZO NOBEL']);
  assert.deepStrictEqual([get('견적종합', 6, 5), get('견적종합', 6, 30), get('견적종합', 7, 30), get('견적종합', 8, 30)], [2, 'OMI', 'CBOL', undefined]);
  assert.deepStrictEqual(ops.filter(o => o.op === 'checkbox').map(o => [o.r1, o.r2]), [[5, 7]]);
  assert.match(get('견적종합', 6, 29), /COUNTIFS\(\$E\$5:\$E\$7, E6, \$AB\$5:\$AB\$7/);
  assert.strictEqual(get('구매내역서', 12, 2), "=IFERROR(INDEX('견적종합'!$F:$F, MATCH($A12, '견적종합'!$E:$E, 0)), \"\")");
  assert.ok(get('구매내역서', 11, 23).endsWith(', "2027-03-15"&CHAR(10)&"2027-04-15")'));           // Need-by 날짜만 줄마다
  assert.ok(get('구매내역서', 11, 24).endsWith(', 1020, "500"&CHAR(10)&"520")'));                     // 수량도 줄마다 (조정이면 합계)
  assert.ok(ops.some(o => o.op === 'wrap' && o.s === '구매내역서' && o.r === 11 && o.c === 24));
});

test('견적 입력용 시트: 사이트 표와 같은 열, Need-by 여러 건은 날짜(수량)', () => {
  const rows = L.quoteSheetRows_([
    { item: 'KERN00736-001', name: '88TB0110', desc: 'FILM ADHESIVE', qty: 1, uom: 'SH', needBy: '2027-03-01' },
    { item: 'KERC00064', name: 'PRIMER', qty: 1020, uom: 'KT', needBy: '2027-03-15', parts: [{ qty: 500, needBy: '2027-03-15' }, { qty: 520, needBy: '2027-04-15' }] }]);
  assert.deepStrictEqual(rows[0].slice(0, 6), ['No', 'Item code', 'Description', '요청 수량', 'Need-by', 'U/P (단가)']);
  assert.strictEqual(rows[0].length, 15);
  assert.deepStrictEqual(rows[1], [1, 'KERN00736-001', 'FILM ADHESIVE', 1, '2027-03-01', '', '', 1, 'SH', '', '', '', '', '', '']);
  assert.strictEqual(rows[2][4], '2027-03-15(500), 2027-04-15(520)');
  assert.strictEqual(rows[2][2], 'PRIMER');                                 // Description 이 없으면 Item name
  const used = {};
  assert.deepStrictEqual(['A/B:C', 'a/b:c', '사용 방법'].map(n => L.sheetTabName_(n, used)), ['A B C', 'a b c (2)', '사용 방법']);
});

test('구매일정 표시 개월: 기본 12, 늘리면 그만큼 칸·병합·서식 (예전 배열 형식도 그대로)', () => {
  const base = L.toDate_('2026-11-13');
  const ops18 = L.scheduleConfirmOps_(base, { months: 18, bars: [{ start: 0, len: 30 }, { start: 30, len: 6 }] }, {});
  const set = (r, c) => (ops18.filter(o => o.op === 'set' && o.s === '구매일정' && o.r === r && o.c === c).pop() || {}).v;
  const w = ops18.filter(o => o.op === 'width');
  assert.strictEqual(w.length, 36);                                   // 18개월 × 2칸 (E~AN)
  assert.deepStrictEqual([set(5, 5), set(5, 39), set(4, 5), set(4, 9)], [11, 4, '2026년', '2027년']);
  assert.deepStrictEqual(ops18.filter(o => o.op === 'merge' && o.r1 === 4).map(o => [o.c1, o.c2]), [[5, 8], [9, 32], [33, 40]]);   // 2026 · 2027 · 2028(1~4월)
  assert.strictEqual(ops18.filter(o => o.op === 'merge' && o.r1 === 5).length, 18);
  assert.ok(ops18.some(o => o.op === 'cellFmt' && o.r === 6 && o.c === 39 && o.fc === 23));
  assert.deepStrictEqual([set(6, 4), set(7, 4)], ['15.0M', '3.0M']);   // 30칸(15개월)도 잘리지 않음
  const bg = ops18.filter(o => o.op === 'bg' && o.r === 7 && o.color !== '#ffffff').map(o => o.c);
  assert.deepStrictEqual([bg[0], bg[bg.length - 1]], [35, 40]);
  // 예전 형식(막대 배열)·범위 밖 값
  assert.strictEqual(L.scheduleConfirmOps_(base, [{ start: 0, len: 4 }], {}).filter(o => o.op === 'width').length, 24);
  assert.strictEqual(L.schedMonths_({ months: 99 }), 36);
  assert.strictEqual(L.schedMonths_({ months: 3 }), 12);
});

test('업체정보: 기존 업체에 연락처 추가 · 새 업체 등록 · 담당자별 목록', () => {
  const v = [[], ['', '업체명', '이메일', 'SUPPLIER', 'SITE', 'CONTACT'], ['', 'CBOL', 'paul.lee@cbol.com', 'CBOL CORPORATION', 'CBOL', 'Jun Kim_ORDER'], ['', 'CBOL', 'jun.kim@cbol.com', '', '', '']];
  const list = L.parseVendors_(v);
  assert.deepStrictEqual(JSON.parse(JSON.stringify(list[0].people)), [{ email: 'paul.lee@cbol.com', contact: 'Jun Kim_ORDER' }, { email: 'jun.kim@cbol.com', contact: '' }]);
  assert.deepStrictEqual(JSON.parse(JSON.stringify(L.vendorRow_(v, { name: 'cbol', email: 'New@CBOL.com', contact: '홍길동' }))), ['', 'CBOL', 'new@cbol.com', 'CBOL CORPORATION', 'CBOL', '홍길동']);
  assert.deepStrictEqual(JSON.parse(JSON.stringify(L.vendorRow_(v, { isNew: true, name: 'Aerovac', email: 'sales@aerovac.com', supplier: 'AEROVAC SYSTEMS', site: 'KEIGHLEY' }))), ['', 'Aerovac', 'sales@aerovac.com', 'AEROVAC SYSTEMS', 'KEIGHLEY', '']);
  assert.throws(() => L.vendorRow_(v, { isNew: true, name: 'CBOL', email: 'x@cbol.com' }), /이미 등록된 업체/);
  assert.throws(() => L.vendorRow_(v, { name: '없는업체', email: 'x@y.com' }), /찾지 못했습니다/);
  assert.throws(() => L.vendorRow_(v, { name: 'CBOL', email: 'JUN.KIM@cbol.com' }), /이미 CBOL 연락처/);
  assert.throws(() => L.vendorRow_(v, { name: 'CBOL', email: 'jun' }), /이메일/);
});

test('통화: 쓴 통화만 — KRW·JPY 만 쓰면 그 둘만, 원화만이면 환율 없이', () => {
  const base = L.toDate_('2026-11-13');
  const items = [{ item: 'A', uom: 'EA', qty: 1, needBy: L.toDate_('2027-03-01'), quotes: { X: { price: 1000, cur: 'jpy' }, Y: { price: 9000, cur: 'KRW' }, Z: { noReply: true, cur: 'EUR' } } }];
  const ops = L.buildSpotPlan_(items, ['X', 'Y', 'Z'], { USD: 1350, JPY: 9.1 }, base, null, {});
  const get = (s2, r, c) => (ops.filter(o => o.op === 'set' && o.s === s2 && o.r === r && o.c === c).pop() || {}).v;
  assert.deepStrictEqual([2, 3, 4, 5, 6].map(r => get('구매내역서', r, 12)), ['JPY', 'KRW', '', '', '']);
  assert.strictEqual(get('구매내역서', 7, 13), '=M2*$Q$3+M3');
  assert.deepStrictEqual([16, 17, 18, 19].map(c => get('구매내역서', 2, c)), ['', 'JPY', '', '']);
  const sumCurs = ops.filter(o => o.op === 'set' && o.s === '전체구매요약' && o.c === 8 && /^[A-Z]{3}$/.test(o.v)).map(o => o.v);
  assert.deepStrictEqual(sumCurs, ['JPY', 'KRW']);
  const krwOnly = L.buildPurchasePlan_([{ item: 'K', qty: 1, supplier: 'S', cur: 'KRW', price: 1000, priceMode: 'LTA' }], [], {}, base);
  const g2 = (r, c) => (krwOnly.filter(o => o.op === 'set' && o.s === '구매세부내역' && o.r === r && o.c === c).pop() || {}).v;
  assert.deepStrictEqual([g2(3, 10), g2(4, 10), g2(6, 2)], ['TTL(KRW)', 'Total', 'L/I']);
});

test('소요제기 일자 전달 · 진행 중 같은 자재 찾기', () => {
  const p = L.parseRows_([{ item: 'kerc00064', qty: '5', needBy: '2027-01-01', reqDate: '2026/11/10', reqMemo: ' 사업부A ' }, { item: 'A', qty: 1 }]);
  assert.deepStrictEqual([p.requests[0].reqDate, p.requests[0].reqMemo, p.requests[1].reqDate], ['2026-11-10', '사업부A', '']);
  const res = L.classify_(p.requests, [], L.toDate_('2026-11-13'));
  assert.strictEqual(res[0].reqDate, '2026-11-10');
  const idx = L.openItemIndex_([
    { title: 'RFQ 1', owner: 'me@ke.com', created: '2026-11-12', kind: '견적요청서', items: [{ item: 'KERC00064' }, { item: 'kerc00064' }], fixed: [{ item: 'KERN1' }] },
    { title: '구매내역서', owner: 'lee@ke.com', created: '2026-11-11', kind: '계약 구매내역서', items: [{ item: 'KERC00064' }] }], 'me@ke.com');
  assert.deepStrictEqual(JSON.parse(JSON.stringify(idx.KERC00064.map(x => [x.title, x.mine]))), [['RFQ 1', true], ['구매내역서', false]]);
  assert.strictEqual(idx.KERN1.length, 1);
});

test('구매 이력: 줄 만들기 · 견적종합 선정 줄 읽기 · 직전 구매 · 계약 만료 임박', () => {
  const row = L.historyRow_({ reqDate: '2026-11-10', item: 'K1', desc: 'D', supplier: 'CBOL', supplierName: 'CBOL CORP', price: '11.8', cur: 'usd', qty: 3, uom: 'SH', mfg: '3M', lt: '6wks', mode: 'SPOT 견적', reason: '최저가', program: '787', url: 'u', recId: 'R2' }, 'me@ke.com', '2026-11-20');
  assert.deepStrictEqual(JSON.parse(JSON.stringify(row)), ['2026-11-20', '2026-11-10', 'K1', 'D', 'CBOL', 'CBOL CORP', 11.8, 'USD', 3, 'SH', 35.4, '3M', '6wks', 'SPOT 견적', '최저가', '787', 'me@ke.com', 'u', 'R2']);
  assert.strictEqual(L.HISTORY.HEAD.length, row.length);
  const q = Array.from({ length: 4 }, () => []);
  const mk = (sel, item, vendor, price) => { const r = Array(49).fill(''); r[0] = sel; r[1] = sel ? '최저가' : ''; r[5] = item; r[6] = 'desc'; r[29] = vendor; r[30] = 3; r[32] = 'SH'; r[33] = price; r[34] = 'USD'; r[47] = vendor + ' CORP'; return r; };
  q.push(mk(false, 'K1', 'OMI', 12.5), mk(true, 'K1', 'CBOL', 11.8), mk('TRUE', 'K2', 'OMI', 'NO BID'), mk(true, 'k3', 'Aerovac', 79));
  const sel = L.quoteSheetSelected_(q);
  assert.deepStrictEqual(sel.map(h => [h.item, h.supplier, h.price, h.reason, h.supplierName]), [['K1', 'CBOL', 11.8, '최저가', 'CBOL CORP'], ['K3', 'Aerovac', 79, '최저가', 'Aerovac CORP']]);
  const hv = [L.HISTORY.HEAD, ['2026-01-05', '', 'K1', '', 'OMI', '', 10, 'USD', 5], [new Date(2026, 5, 1), '', 'k1', '', 'CBOL', '', 9, 'USD', 7], ['2025-12-01', '', 'K2', '', 'X', '', 1, 'EUR', 1]];
  assert.deepStrictEqual(JSON.parse(JSON.stringify(L.lastPurchases_(hv, ['K1', 'K9']))), { K1: { date: '2026-06-01', year: 2026, qty: 7, cur: 'USD', price: 9, supplier: 'CBOL' } });
  const today = L.toDate_('2026-11-13');
  const ex = L.expiringContracts_([
    { item: 'A', supplier: 'S', priceMode: 'lta', price: 1, cur: 'USD', end: L.toDate_('2026-12-31') },
    { item: 'B', supplier: 'S', priceMode: '3PP', price: 1, cur: 'USD', end: L.toDate_('2026-11-20') },
    { item: 'C', supplier: 'S', priceMode: 'SPOT', price: '', cur: '', end: L.toDate_('2026-11-20') },
    { item: 'D', supplier: 'S', priceMode: 'LTA', price: 1, cur: 'USD', end: L.toDate_('2027-06-30') },
    { item: 'E', supplier: 'S', priceMode: 'LTA', price: 1, cur: 'USD', end: L.toDate_('2026-11-01') }], today, 90);
  assert.deepStrictEqual(ex.map(x => [x.item, x.mode, x.days]), [['B', '3PP', 7], ['A', 'LTA', 48]]);
});

test('발주 마감일: Need-by − 리드타임 − 운송·통관 (Air 14 · Ocean 42 · 기본 21), 비고에 표시', () => {
  assert.deepStrictEqual(['10-12wks', '20Wks', '3M', '45 days', '6주', '4~6', 'ASAP'].map(x => L.leadDays_(x)), [84, 140, 90, 45, 42, null, null]);
  assert.strictEqual(L.leadDays_('4~6', true), 42);
  const today = L.toDate_('2026-11-13');
  assert.deepStrictEqual(JSON.parse(JSON.stringify(L.poDeadline_('2027-06-10', '10-12wks', 'Ocean', today))), { date: '2027-02-04', leadDays: 84, shipDays: 42, days: 83 });
  assert.strictEqual(L.poDeadline_('2027-06-10', '10-12wks', 'Air').date, '2027-03-04');
  assert.strictEqual(L.poDeadline_('2027-06-10', '10-12wks', '').date, '2027-02-25');
  assert.strictEqual(L.poDeadline_('2027-06-10', '', 'Air'), null);
  assert.strictEqual(L.poDeadline_('2026-12-01', '20wks', 'Air', today).days < 0, true);   // 이미 지남
  const c = [{ item: 'A', priceMode: 'LTA', supplier: 'S', price: 1, cur: 'USD', start: L.toDate_('2026-01-01'), end: L.toDate_('2028-12-31'), leadtime: '10wks', shipFrom: 'Ocean' }];
  const r = L.classify_([{ line: 1, item: 'A', qty: 1, needBy: L.toDate_('2027-06-10'), shipFrom: 'Air' }], c, today);
  assert.strictEqual(r[0].alts[0].deadline.date, '2027-03-18');   // 화면에서 Air 로 바꾸면 Air 기준
  const ops = L.buildPurchasePlan_([{ item: 'A', qty: 1, needBy: L.toDate_('2027-06-10'), supplier: 'S', cur: 'USD', price: 1, priceMode: 'LTA', leadtime: '10wks', shipFrom: 'Ocean', remark: '분납 가능' }], ['USD'], { USD: 1 }, today);
  const remark = ops.filter(o => o.op === 'set' && o.s === '구매세부내역' && o.c === 19).pop().v;
  assert.strictEqual(remark, '분납 가능\n발주 마감 2027-02-18');
  assert.ok(ops.some(o => o.op === 'wrap' && o.c === 19));
});

test('진행 중 알림: 회신 기한(미회신 업체 있을 때) · 발주 마감(PO 발행 전)', () => {
  const today = L.toDate_('2026-11-13');
  const rfq = { kind: '견적요청서', draft: 'D', due: '2026-11-14', vendors: ['OMI', 'CBOL', 'AERO'],
    quote: { noReply: { AERO: true }, items: [{ quotes: { CBOL: { price: '11' }, OMI: { price: '' } } }] } };
  assert.deepStrictEqual(L.pendingVendors_(rfq), ['OMI']);
  const a = L.recordAlert_(rfq, today);
  assert.strictEqual(JSON.stringify(a), JSON.stringify({ level: 'soon', due: { date: '2026-11-14', days: 1, pending: ['OMI'], partial: [], level: 'soon' } }));
  assert.strictEqual(L.recordAlert_(Object.assign({}, rfq, { due: '2026-11-10' }), today).level, 'late');
  assert.strictEqual(L.recordAlert_(Object.assign({}, rfq, { due: '2026-11-30' }), today).level, '');      // 아직 여유 → 배지만
  assert.strictEqual(L.recordAlert_(Object.assign({}, rfq, { draft: '' }), today).due, undefined);          // 메일 전
  assert.strictEqual(L.recordAlert_(Object.assign({}, rfq, { spotFile: 'u' }), today).due, undefined);      // 구매내역서까지 만듦
  const buy = { kind: '계약 구매내역서', status: '작성', items: [{ deadline: '2026-12-20' }, { deadline: '2026-11-20' }, { deadline: '2026-11-20' }, {}] };
  assert.strictEqual(JSON.stringify(L.recordAlert_(buy, today).po), JSON.stringify({ date: '2026-11-20', days: 7, count: 2, level: 'soon' }));
  assert.strictEqual(L.recordAlert_(Object.assign({}, buy, { po: { stage: 'PO 발행' } }), today).po, undefined);
  // 견적 구매내역서: 선정 업체 L/T (숫자만이면 주)
  assert.strictEqual(L.spotDeadline_({ needBy: L.toDate_('2027-06-10'), quotes: { A: { lt: '8', sel: true }, B: { lt: '2' } } }).date, '2027-03-25');
  assert.strictEqual(L.spotDeadline_({ needBy: L.toDate_('2027-06-10'), quotes: { A: { lt: '8' } } }), null);
});

test('아침 요약 메일: 급한 것만, 없으면 null', () => {
  const today = L.toDate_('2026-11-13');
  const recs = [
    { title: 'RFQ A', kind: '견적요청서', draft: 'D', due: '2026-11-12', vendors: ['OMI'], quote: {} },
    { title: 'RFQ B', kind: '견적요청서', draft: 'D', due: '2026-12-30', vendors: ['OMI'], quote: {} },
    { title: '구매 <C>', kind: '계약 구매내역서', status: '품의 중', items: [{ deadline: '2026-11-20' }] }];
  const d = L.digest_(recs, [{ item: 'KERC1', mode: 'LTA', supplier: 'AKZO', end: '2026-11-30', days: 17 }, { item: 'K2', days: 60 }], today, 'https://x');
  assert.strictEqual(d.count, 3);
  assert.strictEqual(d.subject, '[소요제기] 2026-11-13 확인할 일 3건');
  assert.ok(/D\+1 RFQ A · 회신 기한 2026-11-12 · 미회신 OMI/.test(d.text));
  assert.ok(!/RFQ B/.test(d.text));
  assert.ok(/구매 &lt;C&gt;/.test(d.html) && /D-7/.test(d.text) && /KERC1 LTA · AKZO/.test(d.text));
  assert.strictEqual(L.digest_([recs[1]], [], today), null);
});

test('단가 이상 경고: 직전 구매 같은 통화 ±30% 초과', () => {
  assert.strictEqual(JSON.stringify(L.priceJump_('13.5', 'usd', { price: 10, cur: 'USD', year: 2026 })), JSON.stringify({ pct: 35, prev: 10, cur: 'USD', year: 2026 }));
  assert.strictEqual(L.priceJump_('6', 'USD', { price: 10, cur: 'USD' }).pct, -40);
  assert.strictEqual(L.priceJump_('12.9', 'USD', { price: 10, cur: 'USD' }), null);
  assert.strictEqual(L.priceJump_('20', 'EUR', { price: 10, cur: 'USD' }), null);
  assert.strictEqual(L.priceJump_('20', 'USD', { price: '', cur: 'USD' }), null);
});

test('사업부 확인 요청 메일: 인사 · 본문 · 제목 링크 · 감사합니다 · 서명', () => {
  const m = L.confirmMail_({ title: "261113 화공자재 구매내역서('26-21차)", url: 'https://docs.google.com/x', name: '김민형' }, '<b>서명</b>');
  assert.ok(m.html.indexOf('안녕하십니까 자재구매 김민형입니다') > 0);
  assert.ok(m.html.indexOf('<a href="https://docs.google.com/x">261113 화공자재 구매내역서(\'26-21차)</a>') > 0);
  assert.ok(m.html.indexOf('해당 건 구매내역서 검토 후 날인 부탁드립니다') < m.html.indexOf('<a href') && m.html.indexOf('감사합니다') > m.html.indexOf('<a href'));
  assert.ok(m.html.endsWith('<div><b>서명</b></div></div>'));
  assert.ok(/^안녕하십니까 자재구매 김민형입니다\n\n해당 건/.test(m.text));
});

test('업체 성적표 · 추천: 요청·회신·견적·최저가(원화)·선정·구매·평균 L/T', () => {
  const rfq = (created, vendors, items, quote) => ({ kind: '견적요청서', created, vendors, items: items.map(i => ({ item: i })), quote });
  const recs = [
    rfq('2026-10-01', ['OMI', 'CBOL', 'AERO'], ['K1', 'K2'], { rates: { USD: 1400 }, noReply: { AERO: true }, items: [
      { quotes: { OMI: { price: '10', cur: 'USD', lt: '4wks' }, CBOL: { price: '13000', cur: 'KRW', lt: '6' , sel: true } } },
      { quotes: { OMI: { price: 'NO BID' }, CBOL: { price: '5', cur: 'USD', lt: '2wks' } } }] }),
    rfq('2026-11-02', ['OMI', 'CBOL'], ['K3'], { rates: { USD: 1400 }, items: [{ quotes: { OMI: { price: '3', cur: 'USD', lt: '8' } } }] }),
    { kind: '계약 구매내역서', vendors: ['X'] }];
  const H = [['등록일', '소요제기 일자', 'Item', 'Description', '업체'], ['', '', 'K1', '', 'CBOL'], ['', '', 'K9', '', 'PPG']];
  const all = JSON.parse(JSON.stringify(L.vendorStats_(recs, H)));
  const by = Object.fromEntries(all.map(s => [s.name, s]));
  assert.deepStrictEqual([by.CBOL.requested, by.CBOL.replied, by.CBOL.quoted, by.CBOL.lowest, by.CBOL.selected, by.CBOL.bought, by.CBOL.replyRate], [2, 1, 2, 1, 1, 1, 50]);
  assert.deepStrictEqual([by.OMI.requested, by.OMI.replied, by.OMI.quoted, by.OMI.lowest, by.OMI.ltWeeks, by.OMI.last], [2, 2, 2, 0, 6, '2026-11-02']);
  assert.deepStrictEqual([by.AERO.replied, by.AERO.replyRate], [0, 0]);
  assert.strictEqual(by.PPG.bought, 1);
  assert.strictEqual(all[0].name, 'CBOL');                    // 최저가·구매가 많은 업체가 먼저
  const hint = JSON.parse(JSON.stringify(L.vendorStats_(recs, H, ['k1'])));
  assert.deepStrictEqual(hint.map(s => [s.name, s.quoted, s.lowest, s.bought, s.items.join()]), [['CBOL', 1, 1, 1, 'K1'], ['OMI', 1, 0, 0, 'K1'], ['AERO', 0, 0, 0, '']]);
});

test('견적요청서 수정: 줄 펼치기, 견적 옮기기(같은 Item), 추가·제거, [Revised]', () => {
  const rows = [{ item: 'K1', name: 'A', uom: 'EA', qty: 5, needBy: '2027-01-10', parts: [{ qty: 2, needBy: '2027-01-10', program: 'X' }, { qty: 3, needBy: '2027-03-10', program: 'Y' }] },
    { item: 'K2', name: 'B', uom: 'RL', qty: 1, needBy: '2027-02-01', program: 'Z' }];
  assert.deepStrictEqual(JSON.parse(JSON.stringify(L.rfqLines_(rows).map(l => [l.item, l.qty, l.needBy, l.program, l.uom]))),
    [['K1', 2, '2027-01-10', 'X', 'EA'], ['K1', 3, '2027-03-10', 'Y', 'EA'], ['K2', 1, '2027-02-01', 'Z', 'RL']]);
  const q = [{ quotes: { OMI: { price: '10' } } }, { quotes: { CBOL: { price: '5' } } }];
  const newRows = L.mergeRfqItems_([{ item: 'k3', name: 'C', qty: 4, needBy: '2027-05-01' }, { item: 'K1', name: 'A', qty: 9, needBy: '2027-01-10' }]);
  const m = L.remapRfqQuote_(rows, q, newRows);
  assert.deepStrictEqual(JSON.parse(JSON.stringify(m)), { quoteItems: [{ quotes: {}, at: 0 }, { quotes: { OMI: { price: '10' } }, at: 1 }], added: ['K3'], removed: ['K2'] });
  // Need-by 별로 나눈 줄: 건수가 같으면 그대로 옮기고, 바뀌면 첫 줄로 합침
  const split = [{ at: 0, part: 0, quotes: { OMI: { price: '9' } } }, { at: 0, part: 1, quotes: { OMI: { price: '8' } } }, { at: 1, quotes: { CBOL: { price: '5' } } }];
  const same = L.remapRfqQuote_(rows, split, L.mergeRfqItems_([{ item: 'K2', name: 'B', qty: 1, needBy: '2027-02-01' }, { item: 'K1', name: 'A', qty: 2, needBy: '2027-01-10' }, { item: 'K1', name: 'A', qty: 3, needBy: '2027-03-10' }]));
  assert.deepStrictEqual(JSON.parse(JSON.stringify(same.quoteItems)), [{ quotes: { CBOL: { price: '5' } }, at: 0 }, { quotes: { OMI: { price: '9' } }, at: 1, part: 0 }, { quotes: { OMI: { price: '8' } }, at: 1, part: 1 }]);
  const fewer = L.remapRfqQuote_(rows, split, L.mergeRfqItems_([{ item: 'K1', name: 'A', qty: 5, needBy: '2027-01-10' }]));
  assert.deepStrictEqual(JSON.parse(JSON.stringify(fewer.quoteItems)), [{ quotes: { OMI: { price: '9' } }, at: 0 }]);
  assert.deepStrictEqual(JSON.parse(JSON.stringify(L.quoteLines_([{ quotes: {} }, { at: 0, part: 1, quotes: {} }]).map(l => [l.at, l.part]))), [[0, null], [0, 1]]);
  assert.strictEqual(L.rfqRevisedPending_({ direct: true, rev: { at: '2026-11-16 10:00' }, mails: [] }), false);
  assert.strictEqual(L.rfqTemplateOf_({ title: 'RFQ_261116_KE_HW_KMH_EFAB' }), 'list');
  assert.strictEqual(L.rfqTemplateOf_({ title: '[KE] RFQ // 261116 X' }), 'month');
  assert.strictEqual(L.rfqTemplateOf_({ title: 'RFQ_261116_x', template: 'month' }), 'month');
  assert.strictEqual(L.rfqRevisedPending_({ rev: { at: '2026-11-16 10:00' }, mails: [{ at: '2026-11-15 09:00' }] }), true);
  assert.strictEqual(L.rfqRevisedPending_({ rev: { at: '2026-11-16 10:00' }, mails: [{ at: '2026-11-16 11:00' }] }), false);
  assert.strictEqual(L.revisedTitle_('[Reminder] [KE] RFQ // x'), '[Revised] [KE] RFQ // x');
  assert.match(L.rfqEmail_([{ name: 'A', qty: 1 }], '11/20', '', { revised: true }).html, /has been revised[\s\S]*due 11\/20/);
});

test('회신 대기: 메일을 보낸 업체만 (메일 없이 나중에 더한 업체는 빼고)', () => {
  const rec = { kind: '견적요청서', draft: 'D', vendors: ['OMI', 'CBOL', 'NEW'], mails: [{ vendors: ['OMI', 'CBOL'] }], quote: { items: [{ quotes: { CBOL: { price: '3' } } }] } };
  assert.deepStrictEqual(L.pendingVendors_(rec), ['OMI']);
  assert.deepStrictEqual(L.pendingVendors_(Object.assign({}, rec, { mails: [] })), ['OMI', 'NEW']);   // 예전 기록(메일 기록 없음)은 모두
});

test('구매일정 0.25개월 칸: 달마다 4칸, 반 너비, 월·연도 병합, L/T 두 자리', () => {
  const base = L.toDate_('2026-11-23');
  const q = L.scheduleConfirmOps_(base, { months: 14, unit: 4, bars: [{ start: 0, len: 18 }, { start: 0, len: 0 }, { start: 0, len: 1 }, { start: 0, len: 0 }, { start: 0, len: 0 }] }, {});
  const G = L.TPL.SCHEDULE;
  assert.deepStrictEqual(q.filter(o => o.op === 'ensureCols').map(o => o.n), [60]);
  assert.strictEqual(q.filter(o => o.op === 'merge' && o.r1 === 5).length, 14);
  assert.deepStrictEqual(q.filter(o => o.op === 'merge' && o.r1 === 5)[0], { op: 'merge', s: G, r1: 5, c1: 5, r2: 5, c2: 8 });
  assert.deepStrictEqual(q.filter(o => o.op === 'merge' && o.r1 === 4).map(o => [o.c1, o.c2]), [[5, 12], [13, 60]]);
  assert.deepStrictEqual([...new Set(q.filter(o => o.op === 'width').map(o => o.px))], [12]);
  assert.deepStrictEqual(q.filter(o => o.op === 'set' && o.c === 4 && o.r >= 6).map(o => o.v), ['4.50M', '', '0.25M', '', '']);
  assert.strictEqual(q.filter(o => o.op === 'bg' && o.r === 6 && o.color !== '#ffffff').length, 18);
  // 반 달(기본)은 예전과 같음: 달마다 2칸, 23px, 소수 한 자리
  const h = L.scheduleConfirmOps_(base, { months: 12, bars: L.SCHEDULE_EXAMPLE }, {});
  assert.strictEqual(L.schedUnit_({ months: 12 }), 2);
  assert.strictEqual(h.filter(o => o.op === 'merge' && o.r1 === 5).length, 12);
  assert.deepStrictEqual([...new Set(h.filter(o => o.op === 'width').map(o => o.px))], [23]);
  assert.deepStrictEqual(h.filter(o => o.op === 'set' && o.c === 4 && o.r >= 6).map(o => o.v), ['4.5M', '5.0M', '0.5M', '3.0M', '0.5M']);
  assert.strictEqual(h.filter(o => o.op === 'cellFmt' && o.c < 25 && o.r > 4).length, 0);   // 템플릿 서식(12개월)은 그대로
});

test('업체정보: 연락처는 같은 업체 마지막 줄 아래, 새 업체는 이름·이메일이 있는 마지막 줄 아래', () => {
  const v = [['업체명', '이메일', 'SUPPLIER', 'SITE', 'CONTACT', '', '메모'],
    ['OMI', 'a@omi.com', 'OMI', 'LA', ''], ['CBOL', 'b@cbol.com', 'CBOL', 'CBOL', ''], ['CBOL', 'c@cbol.com', 'CBOL', 'CBOL', ''],
    ['ABC인터네셔널', 'd@abc.kr', '에이비씨', 1034900782, ''], ['', '', '', '', '', '', '메모만'], ['', '', '', '', '', '', '']];
  assert.strictEqual(L.vendorInsertAt_(v, { name: 'cbol' }), 4);        // CBOL 두 줄(시트 3·4행) 바로 아래
  assert.strictEqual(L.vendorInsertAt_(v, { name: 'OMI' }), 2);
  assert.strictEqual(L.vendorInsertAt_(v, { name: 'GWT', isNew: true }), 5);   // ABC(5행) 아래, 메모 줄은 무시
  const row = L.vendorRow_(v, { name: 'CBOL', email: 'x@cbol.com', contact: 'Kim' });
  assert.deepStrictEqual(row.slice(0, 5), ['CBOL', 'x@cbol.com', 'CBOL', 'CBOL', 'Kim']);
  assert.strictEqual(row.length, 7);
});

test('견적 종합 중복 알림: 다른 진행 중 기록의 같은 Item (표기 달라도)', () => {
  const rec = { items: [{ item: 'KERC00099' }, { item: 'kern00278 ' }, { item: 'KERX1' }] };
  const others = [{ title: 'A', owner: 'lee@ke.com', items: [{ item: 'KERN00278' }] }, { title: 'B', owner: 'me@ke.com', fixed: [{ item: 'KERC00099' }] }];
  const d = L.dupsFor_(rec, others, 'me@ke.com');
  assert.deepStrictEqual(Object.keys(d), ['KERC00099', 'kern00278 ']);
  assert.strictEqual(d.KERC00099[0].mine, true);
  assert.strictEqual(d['kern00278 '][0].title, 'A');
});

test('시트에 쓰는 사람 글자: = + - @ 로 시작하면 글자로 (숫자는 그대로)', () => {
  assert.strictEqual(L.txt_('=> 납기 협의'), "'=> 납기 협의");
  assert.strictEqual(L.txt_('- 별도 운송'), "'- 별도 운송");
  assert.strictEqual(L.txt_('+추가비용'), "'+추가비용");
  assert.strictEqual(L.txt_('@HOME'), "'@HOME");
  assert.strictEqual(L.txt_('-5'), '-5');
  assert.strictEqual(L.txt_('+1.25'), '+1.25');
  assert.strictEqual(L.txt_('MFG COC/TR'), 'MFG COC/TR');
  assert.strictEqual(L.txt_(12), 12);
  // Spot 견적종합: 업체 비고가 = 로 시작해도 수식이 아님, 계산 칸은 그대로 수식
  const ops = L.buildSpotPlan_([{ item: 'KERC1', name: 'A', qty: 1, uom: 'EA', needBy: L.toDate_('2027-01-10'), quotes: { OMI: { price: '10', cur: 'USD', remark: '=비용 별도', review: '-최저가', sel: true } } }],
    ['OMI'], { USD: 1400 }, L.toDate_('2026-11-24'), null, { title: '=t' });
  const at = (s, r, c) => ops.filter(o => o.op === 'set' && o.s === s && o.r === r && o.c === c).map(o => o.v)[0];
  const r = L.SPOT.Q_FIRST;
  assert.strictEqual(at(L.SPOT.QUOTE, r, L.SPOT.Q_REMARK), "'=비용 별도");
  assert.strictEqual(at(L.SPOT.QUOTE, r, 2), "'-최저가");
  assert.ok(/^=E\d+&AD\d+$/.test(at(L.SPOT.QUOTE, r, 3)));
});

test('진행기록 칸 나누기 · 견적 바뀐 것 요약', () => {
  const small = L.packRecord_({ items: [1], quote: { a: 1 } }, false);
  assert.deepStrictEqual([small.out, JSON.parse(small.json).quote.a], [false, 1]);
  const big = L.packRecord_({ items: [1], quote: { t: 'x'.repeat(45000) } }, false);
  assert.deepStrictEqual([big.out, JSON.parse(big.json).quoteRef, big.quote.t.length, big.tooBig], [true, 1, 45000, false]);
  const kept = L.packRecord_({ items: [1], quote: { a: 1 } }, true);   // 한 번 뺀 기록은 계속 따로
  assert.strictEqual(kept.out, true);
  assert.strictEqual(L.packRecord_({ items: ['y'.repeat(50000)] }, false).tooBig, true);
  const d = L.quoteDiff_({ vendors: ['A', 'B'], items: [{ at: 0, quotes: { A: { price: '10', cur: 'USD' }, B: { price: '9' } } }] },
    { vendors: ['A', 'C'], noReply: { C: true }, valid: { A: '2026-12-31' }, items: [{ at: 0, quotes: { A: { price: '12', cur: 'USD', sel: true } } }] }, [{ item: 'KERC1' }]);
  assert.deepStrictEqual(d, ['업체 추가 C', '업체 뺌 B', 'KERC1 A: 단가 10→12, 선정', 'KERC1 B: 단가 9→빈칸', 'C 회신 없음', 'A 유효기간 빈칸→2026-12-31']);
  assert.deepStrictEqual(L.quoteDiff_({ items: [{ quotes: { A: { price: '1' } } }] }, { items: [{ quotes: { A: { price: '1' } } }] }, []), []);
});

test('계약 단가가 비면 경고 · 없는 날짜는 null · 이모지 경계에서 자르지 않음 · Spot 외화', () => {
  const c = L.parseContracts_([['Item', '계약 구분', '업체명', '단가', 'CUR', '계약시작', '계약종료'], ['A1', 'LTA', 'S', '', 'USD', '2026-01-01', '2028-12-31']]);
  const r = L.classify_(L.parseRequest_('A1 5 2027-06-10').requests, c, L.toDate_('2026-11-09'));
  assert.strictEqual(r[0].route, 'contract');
  assert.ok(/단가가 비어/.test(r[0].warnings[0]));
  assert.strictEqual(L.toDate_('2027-02-30'), null);
  assert.strictEqual(L.toDate_('2027-13-01'), null);
  assert.strictEqual(L.fmtDate_(L.toDate_('2028-02-29')), '2028-02-29');
  const t = 'a'.repeat(4) + '😀' + 'b';
  const parts = L.chunkText_(t, 5);
  assert.strictEqual(parts.join(''), t);
  assert.ok(parts.every(p => !/[\uD800-\uDBFF]$/.test(p)), JSON.stringify(parts));
  assert.deepStrictEqual(L.spotCurrencies_([{ quotes: { A: { price: '1', cur: 'jpy' }, B: { price: 'NO BID', cur: 'EUR' }, C: { price: '2', cur: 'KRW' }, D: { price: '3', cur: 'SGD', noReply: true } } },
    { fixed: { cur: 'USD' } }], ['A', 'B', 'C', 'D']), ['JPY', 'USD']);
});

test('확정 환율 기록: 출처(자동 · 환율 탭 · 직접 입력)와 시각', () => {
  const table = { rates: { USD: 1473.47, JPY: 9.4, EUR: 1600 }, info: { USD: { at: '2026-11-25', auto: true }, JPY: { at: '2026-11-20', auto: false }, EUR: { at: '2026-11-01', auto: false } } };
  const fx = L.rateSnapshot_(['USD', 'JPY', 'EUR', 'SGD'], { USD: 1473.47, JPY: 9.4, EUR: 1590, SGD: 0 }, table, '2026-11-25 10:12');
  assert.deepStrictEqual(JSON.parse(JSON.stringify(fx)), { at: '2026-11-25 10:12', rates: {
    USD: { v: 1473.47, src: 'auto', tabAt: '2026-11-25' }, JPY: { v: 9.4, src: 'tab', tabAt: '2026-11-20' }, EUR: { v: 1590, src: 'typed', tab: 1600, tabAt: '2026-11-01' } } });
  assert.strictEqual(L.fxText_(fx), 'USD 1,473.47 (자동 · 환율 탭 수식) · JPY 9.40 (환율 탭 2026-11-20) · EUR 1,590.00 (직접 입력, 환율 탭 1,600.00)');
});

test('단가 읽기: 천 단위 쉼표 · 통화 표시는 빼고 읽음', () => {
  assert.deepStrictEqual(['1,234.50', '$12.50', 'USD 12.5', '12,500원', '₩ 1,250,000', '1,200', 'NO BID', ''].map(L.toNumber_), [1234.5, 12.5, 12.5, 12500, 1250000, 1200, null, null]);
});

test('견적요청서 수정 내역 · [Revised] 메일 표 · KE No 규칙 하나', () => {
  const old = [{ item: 'A1', name: 'A', qty: 100, needBy: '2027-01-10', registered: true }, { item: 'B1', name: 'B', qty: 5, needBy: '2027-02-01', registered: true }, { item: 'C1', name: 'C', qty: 1, needBy: '2027-03-01' }];
  const neu = [{ item: 'A1', name: 'A', qty: 50, needBy: '2027-01-10', registered: true }, { item: 'C1', name: 'C', qty: 1, needBy: '2027-03-01' }, { item: '', name: 'NEW PART', qty: 2, needBy: '', registered: false }];
  const ch = L.rfqChanges_(old, neu);
  assert.deepStrictEqual(ch.map(c => [c.item, c.kind, c.before, c.after]), [
    ['A1', 'changed', '100 · 2027-01-10', '50 · 2027-01-10'], ['B1', 'removed', '5 · 2027-02-01', ''], ['NEW PART', 'added', '', '2 · ASAP']]);
  const m = L.rfqEmail_(neu, '2026-12-01', '', { revised: true, changes: ch });
  assert.ok(/Changes in this revision/.test(m.html) && /<b>Removed<\/b>/.test(m.html) && /- Changed: A1 A \| before 100/.test(m.text));
  assert.strictEqual(L.keNo_({ item: 'A1' }), 'A1');
  assert.strictEqual(L.keNo_({ item: 'A1', registered: false }), 'TBD');
  const ops = L.buildRfqPlan_([{ item: 'A1', name: 'A', qty: 1, needBy: L.toDate_('2027-01-10') }], L.toDate_('2026-11-25'));
  assert.strictEqual(ops.filter(o => o.op === 'set' && o.c === L.RFQ.C.KE)[0].v, 'A1');   // registered 가 없어도 메일과 같게 코드
  const r = L.rfqEmail_([{ item: 'Z9', name: 'Z', qty: 1 }], '', '', { sentOn: '11/20' });
  assert.ok(/remaining items/.test(r.text));
});

test('일부 품목만 견적 낸 업체 → 일부 회신 (재요청 대상)', () => {
  const rec = { kind: '견적요청서', draft: 'D', due: '2026-11-26', vendors: ['A', 'B', 'C'], items: [{ item: 'X' }, { item: 'Y' }], mails: [{ vendors: ['A', 'B', 'C'] }],
    quote: { items: [{ at: 0, quotes: { A: { price: '1' }, B: { price: '2' } } }, { at: 1, quotes: { A: { price: 'NO BID' } } }] } };
  assert.deepStrictEqual(L.partialVendors_(rec), ['B']);
  assert.deepStrictEqual(L.pendingVendors_(rec), ['C']);
  const a = L.recordAlert_(rec, L.toDate_('2026-11-25'));
  assert.deepStrictEqual([a.due.pending, a.due.partial], [['C'], ['B']]);
  assert.strictEqual(L.recordAlert_({ kind: '견적 구매내역서', status: '대체됨', replacedBy: 'N', items: [{ deadline: '2026-11-20' }] }, L.toDate_('2026-11-25')).level, '');
});

test('계약 공백: 곧 시작하는 계약 안내 · 끝난 계약 단가 참고', () => {
  const c = L.parseContracts_([['Item', '계약 구분', '업체명', '단가', 'CUR', '계약시작', '계약종료'],
    ['A1', 'LTA', 'AKZO', 10, 'USD', '2025-01-01', '2026-10-31'], ['A1', 'LTA', 'AKZO', 11, 'USD', '2027-01-01', '2028-12-31']]);
  const r = L.classify_(L.parseRequest_('A1 5 2026-12-15').requests, c, L.toDate_('2026-11-25'))[0];
  assert.strictEqual(r.route, 'rfq');
  assert.ok(r.warnings.some(w => /2027-01-01 이후로 옮기면 LTA \(AKZO, USD 11\)/.test(w)), r.warnings.join('|'));
  assert.ok(r.warnings.some(w => /끝난 계약 단가 참고: USD 10 \(AKZO, 2026-10-31 종료\)/.test(w)));
  assert.deepStrictEqual(JSON.parse(JSON.stringify(r.refPrice)), { price: 10, cur: 'USD', supplier: 'AKZO', end: '2026-10-31', mode: 'LTA' });
});

test('업체 추가 비용 (선택): 업체 · 통화별 줄, 선정했을 때만 금액 (COUNTIFS), VAT 포함은 /1.1, 없으면 그대로', () => {
  const costs = { V1: { costs: [{ name: 'Freight', amount: '150', cur: 'USD' }, { name: 'Hazmat', amount: '50', cur: 'usd' }, { name: 'Handling', amount: '30,000', cur: 'KRW' }, { name: 'x', amount: '' }], mov: { amount: 500, cur: 'USD' } }, V2: { vat: true } };
  assert.deepStrictEqual(L.extraLines_(costs, ['V1', 'V2']).map(x => [x.vendor, x.cur, x.amount, x.names.join('+')]), [['V1', 'USD', 200, 'Freight+Hazmat'], ['V1', 'KRW', 30000, 'Handling']]);
  assert.strictEqual(L.extraNote_(costs.V1), '추가 비용 Freight USD 150 · Hazmat USD 50 · Handling KRW 30,000 / 최소주문 USD 500');
  assert.strictEqual(L.exVat_('110,000'), 100000);
  const items = [{ item: 'K1', name: 'A', qty: 1, uom: 'EA', needBy: L.toDate_('2027-01-10'), quotes: { V1: { price: '10', cur: 'USD', sel: true }, V2: { price: '11,000', cur: 'KRW' } } }];
  const ops = L.buildSpotPlan_(items, ['V1', 'V2'], { USD: 1400 }, L.toDate_('2026-11-25'), null, { costs });
  const at = (s, r, c) => (ops.filter(o => o.op === 'set' && o.s === s && o.r === r && o.c === c).pop() || {}).v;
  const D = L.SPOT.DETAIL, f = L.SPOT.D_FIRST;
  assert.strictEqual(at(D, f + 1, 2), '추가 비용');
  assert.ok(/^=IF\(COUNTIFS\('견적종합'!\$A:\$A, TRUE, '견적종합'!\$AD:\$AD, "V1"\)>0, 200, 0\)$/.test(at(D, f + 1, 12)), at(D, f + 1, 12));
  assert.strictEqual(at(D, f + 2, 11), 'KRW');
  assert.strictEqual(at(L.SPOT.QUOTE, L.SPOT.Q_FIRST + 1, 34), 10000);   // V2 VAT 포함 11,000 → 10,000
  assert.ok(/VAT 포함 견적 11,000/.test(at(L.SPOT.QUOTE, L.SPOT.Q_FIRST + 1, L.SPOT.Q_REMARK)));
  // 추가 비용이 없으면 예전과 같은 계획
  const a = JSON.stringify(L.buildSpotPlan_(items, ['V1', 'V2'], { USD: 1400 }, L.toDate_('2026-11-25'), null, {}));
  const b = JSON.stringify(L.buildSpotPlan_(items, ['V1', 'V2'], { USD: 1400 }, L.toDate_('2026-11-25'), null, { costs: {} }));
  assert.strictEqual(a, b);
  assert.ok(!/추가 비용/.test(a));
  // 품목 사이 굵은 줄
  assert.ok(ops.some(o => o.op === 'bottom' && o.s === L.SPOT.QUOTE && o.style === 'medium' && o.r === L.SPOT.Q_FIRST + 1));
});

test('구매내역서에서 뺀 업체: 견적종합 줄 · 통화에 들어가지 않음', () => {
  const items = [{ item: 'K1', name: 'A', qty: 1, uom: 'EA', needBy: L.toDate_('2027-01-10'), quotes: { V1: { price: '10', cur: 'USD', sel: true }, V2: { price: '9', cur: 'EUR' }, V3: { noReply: true } } }];
  const ops = L.buildSpotPlan_(items, ['V1'], { USD: 1400 }, L.toDate_('2026-11-30'), null, {});
  const vendCol = ops.filter(o => o.op === 'set' && o.s === L.SPOT.QUOTE && o.c === 30).map(o => o.v);
  assert.deepStrictEqual(vendCol, ['V1']);
  const curs = ops.filter(o => o.op === 'set' && o.s === L.SPOT.DETAIL && o.r === 2 && o.c >= 16 && o.c <= 19).map(o => o.v).filter(Boolean);
  assert.deepStrictEqual(curs, ['USD']);   // V2 의 EUR 은 빠짐
});

test('구매일정 분기 보기: 작성일이 든 분기부터, 분기마다 3칸 · 연수 1~5', () => {
  const g = L.schedGeom_({ q: 1, years: 2 }, L.toDate_('2026-11-30'));
  assert.deepStrictEqual([g.q, g.P, g.groups, g.slots, L.fmtDate_(g.start)], [true, 3, 8, 24, '2026-10-01']);
  assert.strictEqual(L.schedYears_({ q: 1, years: 9 }), 5);
  assert.strictEqual(L.schedYears_({ q: 1 }), 1);
  assert.strictEqual(L.schedUnit_({ q: 1, unit: 4 }), 1);
  assert.strictEqual(L.schedLen_(5, 1), '5M');
  const ops = L.scheduleConfirmOps_(L.toDate_('2026-11-30'), { q: 1, years: 2, bars: [{ start: 1, len: 2 }, { start: 3, len: 12 }] }, {});
  const at = (r, c) => (ops.filter(o => o.op === 'set' && o.r === r && o.c === c).pop() || {}).v;
  assert.deepStrictEqual([at(5, 5), at(5, 8), at(5, 26)], ['4Q', '1Q', '3Q']);
  assert.deepStrictEqual([at(4, 5), at(4, 8), at(4, 20)], ['2026년', '2027년', '2028년']);
  assert.ok(ops.some(o => o.op === 'merge' && o.r1 === 5 && o.c1 === 5 && o.c2 === 7));   // 분기 = 3칸
  assert.strictEqual(at(6, 4), '2M'); assert.strictEqual(at(7, 4), '12M');
  const bg = ops.filter(o => o.op === 'bg' && o.r === 7 && o.color !== '#ffffff').map(o => o.c);
  assert.deepStrictEqual([bg[0], bg[bg.length - 1], bg.length], [8, 19, 12]);
  // 월 보기는 그대로 (반 달 2칸)
  const m = L.scheduleConfirmOps_(L.toDate_('2026-11-30'), { months: 12, unit: 2, bars: [] }, {});
  assert.ok(m.some(o => o.op === 'merge' && o.r1 === 5 && o.c1 === 5 && o.c2 === 6));
});

test('HW 양식: 견적 종합 체크 선정 · 구매내역서 찾기 · 업체 칸 · 통화 합계 · 구매요약', () => {
  const items = [
    { item: 'P1', desc: 'RIVET', uom: 'EA', qty: 100, needBy: L.toDate_('2027-05-01'), program: '737',
      quotes: { A: { price: '0.4', cur: 'USD', qty: '100', sel: true }, B: { price: '0.5', cur: 'USD', qty: '100' }, C: { price: 'NO BID' } } },
    { item: 'P2', desc: 'NUT', uom: 'EA', qty: 10, needBy: L.toDate_('2027-03-01'), quotes: { B: { price: '2', cur: 'EUR', qty: '10', sel: true, review: '최단납기' } } }
  ];
  const extra = { costs: { B: { costs: [{ name: 'Freight', amount: 50, cur: 'USD' }], inc: 'EXW', country: 'US' } }, vendorInfo: { a: { supplier: 'ALPHA INC' } }, title: 'T' };
  const ops = L.buildHwPlan_(items, ['A', 'B', 'C'], { USD: 1400, EUR: 1500 }, L.toDate_('2026-11-30'), { q: 1, years: 1, bars: [] }, extra);
  const at = (s, r, c) => (ops.filter(o => o.op === 'set' && o.s === s && o.r === r && o.c === c).pop() || {}).v;
  const Q = L.HW.QUOTE, D = L.HW.DETAIL, S = L.HW.SUMMARY;
  // 견적 종합: 넣는 업체 모두 (C 는 NO BID 회색 줄), 자재마다 3줄 → P2 는 6~8행. A 체크 = 선정, C 선정 키
  assert.deepStrictEqual([at(Q, 3, 1), at(Q, 4, 1), at(Q, 5, 1), at(Q, 7, 1)], [true, false, false, true]);
  assert.strictEqual(at(Q, 3, 3), '=IF(A3=TRUE, "Y"&E3, E3)');
  assert.deepStrictEqual([at(Q, 3, 17), at(Q, 4, 17), at(Q, 5, 17), at(Q, 7, 17)], ['ALPHA INC', 'B', 'C', 'B']);
  assert.strictEqual(at(Q, 5, 9), 'NO BID'); assert.strictEqual(at(Q, 6, 9), undefined);   // P2 의 A 는 견적 없음 (빈 줄)
  assert.strictEqual(at(Q, 3, 18), '최저단가'); assert.strictEqual(at(Q, 7, 18), '최단납기');
  assert.deepStrictEqual([at(Q, 3, 19), at(Q, 7, 19)], ['USD', 'EUR']);
  assert.strictEqual(at(Q, 3, 13), '2027.05.01');
  assert.ok(ops.some(o => o.op === 'checkbox' && o.s === Q && o.r1 === 3 && o.r2 === 8 && o.c === 1));
  // 구매내역서: 업체 3곳 → 남는 13곳(39칸) 지움, CUR 은 업체 칸 바로 다음
  assert.ok(ops.some(o => o.op === 'deleteCols' && o.s === D && o.c === 18 + 9 && o.n === 39));
  assert.strictEqual(at(D, 3, 18 + 9), 'CUR');
  assert.strictEqual(at(D, 3, 18), 'ALPHA INC');
  assert.strictEqual(at(D, 6, 8), '=IFERROR(VLOOKUP("Y"&$B6, \'견적 종합\'!$C:$Q, 5, FALSE), "")');
  assert.strictEqual(at(D, 6, 18), '=IFERROR(IF(VLOOKUP($B6&R$3, \'견적 종합\'!$B:$L, 8, FALSE)&""="", "No Bid", VLOOKUP($B6&R$3, \'견적 종합\'!$B:$L, 8, FALSE)), "No Bid")');
  // 추가 비용 줄 · 통화별 합계 (USD · EUR) · 원화
  assert.strictEqual(at(D, 8, 2), '추가 비용');
  assert.deepStrictEqual([at(D, 10, 9), at(D, 11, 9), at(D, 12, 9)], ['USD', 'EUR', 'KRW']);
  assert.strictEqual(at(D, 12, 10), '=J10*1400+J11*1500');
  // 구매요약: 선정 업체 A · B, 통화가 둘이라 K CUR, Incoterms · 국가
  assert.deepStrictEqual([at(S, 4, 3), at(S, 6, 3), at(S, 7, 3), at(S, 6, 9), at(S, 6, 11)], ['ALPHA INC', 'B', '(공급사, US)', 'EXW', 'EUR']);
  // 구매일정계획 · 사업부담당확인
  assert.strictEqual(at(L.HW.SCHEDULE, 3, 5), '4Q');
  assert.strictEqual(at(L.HW.CONFIRM, 1, 2), '품의 제목');
  // 나눈 줄은 만들지 않음
  assert.throws(() => L.buildHwPlan_([Object.assign({}, items[0], { part: 0 })], ['A'], { USD: 1 }, L.toDate_('2026-11-30'), null, {}), /자재마다 한 줄/);
});

test('HW 견적 종합에서 선정 줄 읽기 (완료 · 구매 이력)', () => {
  const rows = [[], [], [true, 'P1ALPHA', 'YP1', 1, 'P1', 'RIVET', 100, 'EA', 0.4, '8 W', '', 'AHG', '2027.05.01', '', '', '737', 'ALPHA INC', '최저단가', 'USD'],
    [false, 'P1BETA', 'P1', 1, 'P1', 'RIVET', 100, 'EA', 0.5, '', '', '', '', '', '', '', 'BETA', '', 'USD'],
    [true, 'P2BETA', 'YP2', 2, 'P2', 'NUT', 10, 'EA', 2, '', '', '', '', '', '', '', 'BETA', '최단납기', 'EUR'],
    [true, 'P3C', 'YP3', 3, 'P3', 'X', 1, 'EA', 'NO BID', '', '', '', '', '', '', '', 'C', '', '']];
  const sel = L.hwQuoteSelected_(rows);
  assert.deepStrictEqual(sel.map(h => [h.item, h.supplier, h.price, h.cur, h.reason]), [['P1', 'ALPHA INC', 0.4, 'USD', '최저단가'], ['P2', 'BETA', 2, 'EUR', '최단납기']]);
});

test('HW 양식: _proto 서식 원본은 1~26열만 (구글 시트로 바꾸면 _proto 탭이 Z열까지만 남음)', () => {
  const items = [{ item: 'P1', uom: 'EA', qty: 1, needBy: L.toDate_('2027-05-01'), quotes: { A: { price: '1', cur: 'USD', qty: '1', sel: true } } }];
  const extra = { costs: { A: { costs: [{ name: 'Freight', amount: 5, cur: 'USD' }] } } };
  [3, 16, 19].forEach(nv => {
    const vs = Array.from({ length: nv }, (_, i) => i ? 'V' + i : 'A');
    const ops = L.buildHwPlan_(items, vs, { USD: 1400 }, L.toDate_('2026-12-02'), { q: 1, years: 2, bars: [] }, extra);
    const bad = ops.filter(o => (o.fs === L.HW.PROTO && o.fc > 26) || (o.op === 'fmt' && o.c2 > 26));
    assert.deepStrictEqual(bad, [], nv + '곳');
  });
});

test('업체 물종: 물종 열(쉼표) 읽기 · 여러 줄 합치기 · 이름 맞추기 · 새 연락처는 그 업체 물종을 이어 씀', () => {
  const v = [['업체명', '이메일', 'SUPPLIER', 'SITE', 'CONTACT', '', '물종'],
    ['OMI', 'a@omi.com', '', '', '', '', 'chemical, process'],
    ['OMI', 'b@omi.com', '', '', '', '', 'Non-Metal'],
    ['PPG', 'p@ppg.com', '', '', '', '', ''],
    ['ALIGN', 'x@align.com', '', '', '', '', 'Hardware; Consumable']];
  assert.strictEqual(L.vendorCols_(v).cg, 6);
  assert.deepStrictEqual(JSON.parse(JSON.stringify(L.parseVendors_(v).map(x => [x.name, x.cats]))),
    [['OMI', ['Chemical', 'Process', 'Non Metal']], ['PPG', []], ['ALIGN', ['Hardware', 'Consumable']]]);
  assert.strictEqual(L.vendorRow_(v, { name: 'omi', email: 'c@omi.com' })[6], 'Chemical, Process');
  assert.strictEqual(L.vendorRow_(v, { name: 'NEW', email: 'n@new.com', isNew: true, cats: ['metal', 'HARDWARE'] })[6], 'Metal, Hardware');
  assert.strictEqual(L.vendorCols_([['업체명', '이메일']]).cg, -1);   // 물종 열이 없어도 그대로
});

test('NO BID: 단가 0 도 NO BID (통화 · 견적 여부에서 빠짐)', () => {
  assert.deepStrictEqual(['NO BID', 'no bid', '0', '0.00', 0, '$0', '0 USD', '0.5', '', null, '12'].map(v => L.isNoBid_(v)), [true, true, true, true, true, true, true, false, false, false, false]);
  const items = [{ item: 'K1', quotes: { A: { price: '0', cur: 'EUR' }, B: { price: '10', cur: 'USD' } } }];
  assert.deepStrictEqual(JSON.parse(JSON.stringify(L.spotCurrencies_(items, ['A', 'B']))), ['USD']);
});
