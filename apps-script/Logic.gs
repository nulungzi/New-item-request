// ===== 소요제기 판정 웹앱 · Logic.gs =====
// 판정·계산 함수 (Google 서비스를 쓰지 않는 순수 함수). Apps Script 편집기의 Logic.gs 에 이 파일 전체를 붙여넣습니다.
// Code.gs 와 함께 있어야 동작합니다.

/**
 * 순수 로직 (Google 서비스 호출 없음)
 */

// 자재정보 시트 열 이름 → 내부 키. 공백/대소문자/줄바꿈은 무시하고 비교한다.
var MASTER_COLUMNS = {
  item: ['Item', 'Item No.', '품번'],
  priceMode: ['계약 구분', 'Price Mode'],
  supplier: ['업체명', 'Supplier'],
  price: ['단가', 'Unit Price'],
  cur: ['CUR'],
  start: ['계약시작'],
  end: ['계약종료'],
  moq: ['MOQ'],
  uom: ['UOM'],
  desc: ['Description'],
  material: ['Material'],
  program: ['Program'],
  product: ['Product Name'],
  shipFrom: ['Ship From', 'Ship Form', 'Shipment'],
  leadtime: ['Leadtime', 'Lead Time', 'L/T'],
  shelfLife: ['Shelf Life'],
  taxCode: ['Tax Code'],
  qpl: ['QPL', 'QPL(Mfg)', 'MFG']
};

/**
 * 사람이 적은 글자를 시트에 쓸 때: = + - @ 로 시작하면 시트가 수식으로 읽으므로 앞에 ' 를 붙여 글자로 둠
 * (화면에는 ' 없이 보이고, 엑셀로 내려받아도 글자). 숫자(-5, +1.2)와 숫자·날짜가 아닌 값은 그대로
 */
function txt_(v) {
  return typeof v === 'string' && /^\s*[=+\-@]/.test(v) && !/^\s*[-+]?[\d,]*\.?\d+\s*$/.test(v) ? "'" + v : v;
}

/*
 * 진행기록 한 칸(품목 JSON)은 구글 시트 한 칸 한도(50,000자) 안에 있어야 함.
 * 커지면 견적(quote)을 '견적데이터' 탭으로 빼고 기록에는 quoteRef 표시만 남김 (Code.gs 가 나눠 저장)
 */
var RECORD_JSON_MAX = 40000, RECORD_CELL_MAX = 49000;
var RECORD_TOO_BIG = '이 기록은 품목이 너무 많아 저장할 수 없습니다 (시트 한 칸 한도). 품목을 나눠 두 건으로 만들어 주세요.';
/** cur: 기록 JSON 객체(quote 포함), keepOut: 이미 견적을 따로 둔 기록 → {json, out, quote, tooBig} */
function packRecord_(cur, keepOut) {
  var s = JSON.stringify(cur);
  if (!keepOut && s.length <= RECORD_JSON_MAX) return { json: s, out: false, quote: null, tooBig: s.length > RECORD_CELL_MAX };
  var rest = {};
  Object.keys(cur).forEach(function (k) { if (k !== 'quote' && k !== 'quoteRef') rest[k] = cur[k]; });
  if (cur.quote) rest.quoteRef = 1;
  var t = JSON.stringify(rest);
  return { json: t, out: true, quote: cur.quote || null, tooBig: t.length > RECORD_CELL_MAX };
}

/**
 * 견적 저장 때 바뀐 것 (변경기록용): 단가 · 통화 · 수량 · 선정 · 회신 없음 · 유효기간 · 업체
 * items: 견적요청서 품목(Item code 를 찾으려고). 최대 limit 줄, 넘으면 '외 n건'
 */
function quoteDiff_(a, b, items, limit) {
  a = a || {}; b = b || {}; limit = limit || 30;
  var out = [], lab = function (x, i) {
    var at = x && x.at !== undefined ? x.at : i, it = (items || [])[at] || {};
    return String(it.item || ('L/I ' + (at + 1))) + (x && x.part !== undefined ? ' #' + (x.part + 1) : '');
  };
  var key = function (x, i) { return (x && x.at !== undefined ? x.at : i) + '/' + (x && x.part !== undefined ? x.part : ''); };
  var ia = {}; (a.items || []).forEach(function (x, i) { ia[key(x, i)] = x; });
  var va = a.vendors || [], vb = b.vendors || [];
  vb.forEach(function (v) { if (va.length && va.indexOf(v) < 0) out.push('업체 추가 ' + v); });
  va.forEach(function (v) { if (vb.indexOf(v) < 0) out.push('업체 뺌 ' + v); });
  var F = [['price', '단가'], ['cur', '통화'], ['qty', '수량']];
  (b.items || []).forEach(function (x, i) {
    var old = ia[key(x, i)] || {}, qa = old.quotes || {}, qb = (x && x.quotes) || {};
    Object.keys(qb).concat(Object.keys(qa).filter(function (v) { return !qb[v]; })).forEach(function (v) {
      var p = qa[v] || {}, q = qb[v] || {}, ch = [];
      F.forEach(function (f) {
        var o = String(p[f[0]] == null ? '' : p[f[0]]).trim(), n = String(q[f[0]] == null ? '' : q[f[0]]).trim();
        if (o !== n) ch.push(f[1] + ' ' + (o || '빈칸') + '→' + (n || '빈칸'));
      });
      if (!!p.sel !== !!q.sel) ch.push(q.sel ? '선정' : '선정 해제');
      if (ch.length) out.push(lab(x, i) + ' ' + v + ': ' + ch.join(', '));
    });
  });
  var nr = function (o) { return Object.keys(o || {}).filter(function (v) { return o[v]; }); };
  nr(b.noReply).forEach(function (v) { if (!(a.noReply || {})[v]) out.push(v + ' 회신 없음'); });
  nr(a.noReply).forEach(function (v) { if (!(b.noReply || {})[v]) out.push(v + ' 회신 없음 풀림'); });
  Object.keys(b.valid || {}).concat(Object.keys(a.valid || {})).forEach(function (v, k, all) {
    if (all.indexOf(v) !== k) return;
    var o = (a.valid || {})[v] || '', n = (b.valid || {})[v] || '';
    if (o !== n) out.push(v + ' 유효기간 ' + (o || '빈칸') + '→' + (n || '빈칸'));
  });
  return out.length > limit ? out.slice(0, limit).concat(['외 ' + (out.length - limit) + '건']) : out;
}

/**
 * 확정 환율 기록: 파일을 만들 때 쓴 환율 값 · 출처 · 시각을 기록에 고정 (나중에 금액을 설명할 수 있게)
 *   curs: 쓴 외화, rates: 화면에서 적은 값, table: 환율 탭 {rates, info:{cur:{at, auto}}} (저장하기 전), at: 'yyyy-MM-dd HH:mm'
 *   src: 'auto' 환율 탭 수식(GOOGLEFINANCE 등)과 같음 · 'tab' 환율 탭(손으로 적은 값)과 같음 · 'typed' 화면에서 다르게 적음
 */
function rateSnapshot_(curs, rates, table, at) {
  var out = { at: at || '', rates: {} };
  table = table || { rates: {}, info: {} };
  (curs || []).forEach(function (c) {
    var v = Number((rates || {})[c]);
    if (!(v > 0)) return;
    var tv = Number((table.rates || {})[c]), inf = (table.info || {})[c] || {}, same = tv > 0 && Math.abs(tv - v) < 0.005;
    out.rates[c] = { v: v, src: same ? (inf.auto ? 'auto' : 'tab') : 'typed' };
    if (tv > 0 && !same) out.rates[c].tab = tv;
    if (inf.at) out.rates[c].tabAt = inf.at;
  });
  return out;
}
/** 'USD 1,400.00 (자동) · JPY 9.50 (직접 입력, 환율 탭 9.40)' */
function fxText_(fx) {
  var SRC = { auto: '자동 · 환율 탭 수식', tab: '환율 탭', typed: '직접 입력' };
  return Object.keys((fx && fx.rates) || {}).map(function (c) {
    var x = fx.rates[c], n = function (v) { return Number(v).toFixed(2).replace(/\B(?=(\d{3})+(?!\d))/g, ','); };
    return c + ' ' + n(x.v) + ' (' + SRC[x.src] + (x.src === 'typed' && x.tab ? ', 환율 탭 ' + n(x.tab) : '') + (x.src === 'tab' && x.tabAt ? ' ' + x.tabAt : '') + ')';
  }).join(' · ');
}

/*
 * 업체별 추가 비용 · 조건 (선택): extra[업체] = {costs:[{name, amount, cur}], vat: 단가가 VAT 포함, mov:{amount, cur} 최소주문금액}
 *   없으면 아무것도 바뀌지 않음
 */
var EXTRA_NAMES = ['Freight', 'Hazmat', 'Handling', 'Packing', '통관 · 검사', '기타'];
/** 업체 · 통화별로 합친 추가 비용 줄 [{vendor, cur, amount, names}] (금액이 0 보다 큰 것만, vendors 순서) */
function extraLines_(extra, vendors) {
  var out = [];
  (vendors || []).forEach(function (v) {
    var by = {}, order = [];
    (((extra || {})[v] || {}).costs || []).forEach(function (c) {
      var a = toNumber_(c && c.amount), cur = String((c && c.cur) || '').trim().toUpperCase() || 'KRW';
      if (!(a > 0)) return;
      if (!by[cur]) { by[cur] = { vendor: v, cur: cur, amount: 0, names: [] }; order.push(cur); }
      by[cur].amount = Math.round((by[cur].amount + a) * 100) / 100;
      by[cur].names.push(String(c.name || '기타').trim() || '기타');
    });
    order.forEach(function (c) { out.push(by[c]); });
  });
  return out;
}
/** 견적종합 Supplier Remarks 에 붙일 글: '추가 비용 Freight USD 150 · Hazmat USD 50 / 최소주문 USD 500' */
function extraNote_(x) {
  if (!x) return '';
  var f = function (n) { return qtyText_(n); };
  var cs = (x.costs || []).filter(function (c) { return toNumber_(c && c.amount) > 0; }).map(function (c) { return (String(c.name || '기타').trim() || '기타') + ' ' + (String(c.cur || 'KRW').toUpperCase()) + ' ' + f(toNumber_(c.amount)); });
  var mov = x.mov && toNumber_(x.mov.amount) > 0 ? '최소주문 ' + String(x.mov.cur || 'KRW').toUpperCase() + ' ' + f(toNumber_(x.mov.amount)) : '';
  return [cs.length ? '추가 비용 ' + cs.join(' · ') : '', mov, String(x.inc || '').trim() ? 'Incoterms ' + String(x.inc).trim() : ''].filter(Boolean).join(' / ');
}
/** VAT 포함 견적이면 VAT 제외 단가 (/1.1, 소수 둘째 자리) */
function exVat_(price) { var n = toNumber_(price); return n === null ? price : Math.round(n / 1.1 * 100) / 100; }

/** Spot 견적 구매내역서에 들어갈 외화 (KRW 제외): 계약 줄 통화 + 회신 없음 · NO BID 가 아닌 견적의 통화 */
function spotCurrencies_(items, vendors, extra) {
  var out = [];
  var add = function (c) { c = String(c || '').trim().toUpperCase(); if (c && c !== 'KRW' && out.indexOf(c) < 0) out.push(c); };
  extraLines_(extra, vendors || []).forEach(function (x) { add(x.cur); });   // 업체 추가 비용 통화
  (items || []).forEach(function (it) {
    if (it.fixed) { add(it.fixed.cur); return; }
    (vendors || Object.keys(it.quotes || {})).forEach(function (v) {
      var q = (it.quotes || {})[v];
      if (!q || q.noReply) return;
      var pr = String(q.price == null ? '' : q.price).trim();
      if (pr && !isNoBid_(pr)) add(q.cur);
    });
  });
  return out;
}
/** 글자를 size 자 안팎으로 나눔. 이모지 같은 두 칸짜리 글자(서로게이트 쌍)는 가운데서 자르지 않음 */
function chunkText_(text, size) {
  var out = [], i = 0;
  text = String(text || '');
  while (i < text.length) {
    var end = Math.min(text.length, i + size), c = text.charCodeAt(end - 1);
    if (end < text.length && c >= 0xD800 && c <= 0xDBFF) end--;
    out.push(text.slice(i, end));
    i = end;
  }
  return out;
}

/** 중복 없이 처음 나온 순서대로 (빈 값 제외) */
function uniq_(arr) {
  var out = [];
  (arr || []).forEach(function (x) { if (x !== '' && x !== null && x !== undefined && out.indexOf(x) < 0) out.push(x); });
  return out;
}

function headerKey_(s) {
  return String(s == null ? '' : s).replace(/[\s\-_]+/g, '').toLowerCase();   // 공백·하이픈·밑줄 무시 (Shelf-Life = Shelf Life)
}

function itemKey_(s) {
  return String(s == null ? '' : s).trim().replace(/\s+/g, ' ').toUpperCase();
}

function toDate_(v) {
  if (Object.prototype.toString.call(v) === '[object Date]') return isNaN(v) ? null : new Date(v.getFullYear(), v.getMonth(), v.getDate());
  var m = String(v == null ? '' : v).trim().match(/^(\d{4})[-./](\d{1,2})[-./](\d{1,2})/);
  if (!m) return null;
  var d = new Date(+m[1], +m[2] - 1, +m[3]);
  return d.getMonth() === +m[2] - 1 && d.getDate() === +m[3] ? d : null;   // 2027-02-30 · 13월 같은 없는 날짜는 null (다음 달로 넘기지 않음)
}

function fmtDate_(d) {
  if (!d) return '';
  var p = function (n) { return (n < 10 ? '0' : '') + n; };
  return d.getFullYear() + '-' + p(d.getMonth() + 1) + '-' + p(d.getDate());
}

/**
 * 글자 → 숫자. 천 단위 쉼표(1,234.50)와 띄어쓰기, 앞뒤의 통화 표시($ € ¥ ₩ £ · USD 12 · 12원)는 빼고 읽음.
 * 쉼표는 늘 천 단위로 봄 (유럽식 소수점 쉼표 12,50 은 쓰지 않음)
 */
/** 견적 단가가 NO BID 인지: 'NO BID' 글자 또는 0 (업체가 견적 불가 품목을 0 으로 보내는 경우가 많음) */
function isNoBid_(p) { var t = String(p == null ? '' : p).trim(); return /^no\s*bid$/i.test(t) || (t !== '' && toNumber_(t) === 0); }
function toNumber_(v) {
  if (typeof v === 'number') return v;
  var s = String(v == null ? '' : v).replace(/[,\s\u00a0]/g, '')
    .replace(/^(?:US\$|S\$|[A-Za-z]{3}(?=[\d.+-]))|^[$€¥₩£￦]/, '').replace(/(?:[A-Za-z]{3}|원)$/, '');
  var n = parseFloat(s);
  return isNaN(n) ? null : n;
}

/** 2차원 배열(시트 값)에서 머리글 행을 찾아 계약 목록으로 변환. 머리글은 상위 10행 안 어디에 있어도 된다. */
function parseContracts_(values) {
  var hRow = -1, idx = {};
  for (var r = 0; r < Math.min(values.length, 10) && hRow < 0; r++) {
    var keys = values[r].map(headerKey_);
    if (keys.indexOf(headerKey_('Item')) >= 0 || keys.indexOf(headerKey_('품번')) >= 0) {
      hRow = r;
      Object.keys(MASTER_COLUMNS).forEach(function (k) {
        idx[k] = -1;
        MASTER_COLUMNS[k].forEach(function (alias) {
          var i = keys.indexOf(headerKey_(alias));
          if (i >= 0 && idx[k] < 0) idx[k] = i;
        });
      });
    }
  }
  if (hRow < 0) throw new Error('자재정보 시트에서 "Item" 머리글을 찾지 못했습니다.');

  var out = [];
  for (var i = hRow + 1; i < values.length; i++) {
    var row = values[i];
    var get = function (k) {
      var v = idx[k] >= 0 ? row[idx[k]] : '';
      return typeof v === 'string' && /^\s*-\s*$/.test(v) ? '' : v;   // '-' 는 빈칸 (Spot 자재의 업체·단가·기간 등)
    };
    var item = itemKey_(get('item'));
    if (!item) continue;
    out.push({
      row: i + 1,
      item: item,
      priceMode: String(get('priceMode')).trim(),
      supplier: String(get('supplier')).trim(),
      price: toNumber_(get('price')),
      cur: String(get('cur')).trim().toUpperCase(),
      start: toDate_(get('start')),
      end: toDate_(get('end')),
      moq: get('moq'),
      uom: String(get('uom')).trim(),
      desc: String(get('desc')).trim(),
      material: String(get('material')).trim(),
      program: String(get('program')).trim(),
      product: String(get('product')).trim(),
      shipFrom: String(get('shipFrom')).trim(),
      leadtime: String(get('leadtime')).trim(),
      shelfLife: String(get('shelfLife')).trim(),
      taxCode: get('taxCode') === '' ? '' : get('taxCode'),
      qpl: String(get('qpl')).trim()
    });
  }
  return out;
}

/** 날짜 표기 통일: 2026-12-15, 2026.12.15, 2026. 12. 15., 2026/12/15, 12/15/2026 → 2026-12-15 */
function normDates_(line) {
  return line
    .replace(/(\d{4})\s*[-./]\s*(\d{1,2})\s*[-./]\s*(\d{1,2})\.?/g, '$1-$2-$3')
    .replace(/\b(\d{1,2})\/(\d{1,2})\/(\d{4})\b/g, '$3-$1-$2');
}

/**
 * 소요제기 붙여넣기 파싱. 한 줄에 "Item  수량  Need-by-date  Program(선택)".
 * 엑셀에서 복사한 탭 구분, 쉼표, 공백 구분 모두 허용. 수량이 숫자가 아닌 줄(머리글 등)은 건너뛴다.
 * 날짜처럼 생긴 칸은 위치와 상관없이 Need-by-date로 본다.
 */
function parseRequest_(text) {
  var out = [], skipped = [];
  String(text || '').split(/\r?\n/).forEach(function (line, n) {
    if (!line.trim()) return;
    line = normDates_(line);
    var cells;
    if (line.indexOf('\t') >= 0) {
      cells = line.split('\t').map(function (c) { return c.trim(); });
    } else {
      // 공백 구분: 품번에 공백이 있을 수 있음 (예: "10-60754-279 42L 50 2027-06-10").
      // 날짜 바로 앞(날짜가 없으면 둘째 이후 첫) 숫자 칸을 수량으로 보고, 그 앞은 모두 품번으로 합친다.
      var t = line.trim().split(/\s*,\s*|\s+/);
      var isNum = function (x) { return /^\d[\d,]*(\.\d+)?$/.test(x); };
      var di = -1;
      t.forEach(function (x, i) { if (di < 0 && i > 0 && /^\d{4}-\d{1,2}-\d{1,2}$/.test(x)) di = i; });
      var k = -1;
      if (di > 1 && isNum(t[di - 1])) k = di - 1;
      for (var i = 1; k < 0 && i < t.length; i++) if (isNum(t[i])) k = i;
      cells = k > 0 ? [t.slice(0, k).join(' ')].concat(t.slice(k)) : t;
    }
    var qty = toNumber_(cells[1]);
    if (!cells[0] || qty === null) { skipped.push(n + 1); return; }
    var needBy = null, rest = [];
    cells.slice(2).forEach(function (c) {
      var d = !needBy && /^\d{4}-\d{1,2}-\d{1,2}$/.test(c) ? toDate_(c) : null;
      if (d) needBy = d; else if (c) rest.push(c);
    });
    out.push({ line: n + 1, item: itemKey_(cells[0]), qty: qty, needBy: needBy, program: rest.join(' ') });
  });
  return { requests: out, skipped: skipped };
}

/**
 * 화면 표 입력 → 요청 목록. rows: [{item, qty, needBy:'yyyy-mm-dd', program, shipFrom, taxCode}]
 * Item·수량이 없는 행은 건너뛰고 행 번호를 skipped 에 담는다.
 */
function parseRows_(rows) {
  var out = [], skipped = [];
  (rows || []).forEach(function (r, i) {
    var item = itemKey_(r.item), qty = toNumber_(r.qty);
    if (!item && (qty === null || qty === undefined)) return;
    if (!item || qty === null) { skipped.push(i + 1); return; }
    out.push({
      line: i + 1, item: item, qty: qty, needBy: toDate_(r.needBy),
      program: String(r.program || '').trim(),
      shipFrom: String(r.shipFrom || '').trim(),
      shelfLife: String(r.shelfLife || '').trim(),
      taxCode: String(r.taxCode == null ? '' : r.taxCode).trim(),
      reqDate: toDate_(r.reqDate) ? fmtDate_(toDate_(r.reqDate)) : '', reqMemo: String(r.reqMemo || '').trim()   // 소요제기 일자
    });
  });
  return { requests: out, skipped: skipped };
}

/** "10-12wks", "8 weeks", "30 days" → 최대 일수. 모르면 null */
/**
 * 리드타임 글자 → 일수 (범위면 긴 쪽). '10-12wks' 70, '20Wks' 140, '3M' 90, '45 days' 45.
 * bareWeeks: 단위가 없으면 주로 봄 (견적의 L/T (WKS) 칸: '4~6' → 42)
 */
function leadDays_(s, bareWeeks) {
  var t = String(s == null ? '' : s).toLowerCase();
  var m = t.match(/(\d+(?:\.\d+)?)(?:\s*[-~]\s*(\d+(?:\.\d+)?))?\s*(wk|week|w\b|day|d\b|주|일|month|mon|m\b|개월|달)/);
  if (m) {
    var n = +(m[2] || m[1]);
    return Math.round(/^(day|d|일)/.test(m[3]) ? n : /^(month|mon|m|개월|달)/.test(m[3]) ? n * 30 : n * 7);
  }
  if (bareWeeks) { var b = t.match(/^\s*(\d+(?:\.\d+)?)(?:\s*[-~]\s*(\d+(?:\.\d+)?))?\s*$/); if (b) return Math.round(+(b[2] || b[1]) * 7); }
  return null;
}
/**
 * 발주 마감일 = 가장 이른 Need-by − 업체 리드타임 − 운송·통관·검사 기간 (Air 14일 · Ocean 42일 · 모르면 21일)
 * 리드타임을 모르면 null. today 를 주면 남은 날(days, 음수면 지남)도
 */
var SHIP_DAYS = { air: 14, ocean: 42, '': 21 };
function poDeadline_(needBy, leadtime, shipFrom, today, bareWeeks) {
  var nb = toDate_(needBy), ld = leadDays_(leadtime, bareWeeks);
  if (!nb || ld === null) return null;
  var sk = String(shipFrom || '').trim().toLowerCase(), ship = SHIP_DAYS[sk] !== undefined ? SHIP_DAYS[sk] : SHIP_DAYS[''];
  var d = new Date(nb.getFullYear(), nb.getMonth(), nb.getDate() - ld - ship);
  var out = { date: fmtDate_(d), leadDays: ld, shipDays: ship };
  if (today) out.days = Math.round((d - toDate_(today)) / 86400000);
  return out;
}

/**
 * MOQ 칸 읽기. 숫자만 → 최소 주문 수량, "Min 28" → 최소 28, "Multi 2" → 2개 단위. '-', '없음', 빈칸 → 제한 없음
 * 예: "Min 28, Multi 2" → {min: 28, multi: 2}, 6000 → {min: 6000, multi: 0}
 */
function parseMoq_(v) {
  if (typeof v === 'number') return { min: v > 0 ? v : 0, multi: 0 };
  var s = String(v == null ? '' : v).replace(/,(?=\d{3}\b)/g, '').trim();
  var num = function (re) { var m = s.match(re); return m ? parseFloat(m[1]) : 0; };
  var min = num(/min(?:imum)?\.?\s*[:=]?\s*(\d+(?:\.\d+)?)/i);
  var multi = num(/mul(?:ti(?:ple)?)?\.?\s*(?:of)?\s*[:=]?\s*(\d+(?:\.\d+)?)/i);
  if (!min && !multi && /^\d+(\.\d+)?$/.test(s)) min = parseFloat(s);
  return { min: min, multi: multi };
}

/** MOQ 기준에 맞는 가장 가까운(이상) 주문 수량 */
function moqQty_(qty, moq) {
  var n = Math.max(Number(qty) || 0, moq.min || 0);
  if (moq.multi > 0) n = Math.ceil(n / moq.multi - 1e-9) * moq.multi;
  return n;
}

/** MOQ 경고 문구 (문제 없으면 '') */
function moqWarning_(qty, moqCell) {
  var m = parseMoq_(moqCell);
  if (!m.min && !m.multi) return '';
  var fit = moqQty_(qty, m);
  if (fit === Number(qty)) return '';
  var rule = [m.min ? '최소 ' + m.min : '', m.multi ? m.multi + '개 단위' : ''].filter(String).join(', ');
  return '수량 ' + qty + ' → MOQ(' + rule + ') · ' + fit + '개로 주문';
}

/** 계약 품목 확인 메시지: MOQ 미달, Need-by 누락·지남, 리드타임 부족 (today = 작성일) */
function needByWarnings_(q, c, today) {
  var w = [];
  var moqMsg = moqWarning_(q.qty, c.moq);
  if (moqMsg) w.push(moqMsg);
  if (!q.needBy) { w.push('Need-by-date 없음 — 작성일 기준으로 판정'); return w; }
  if (q.needBy < today) { w.push('Need-by가 작성일보다 이전'); return w; }
  var ld = leadDays_(c.leadtime);
  if (ld && q.needBy - today < ld * 86400000) w.push('리드타임(' + c.leadtime + ') 부족');
  return w;
}

/**
 * 각 소요 품목을 그 품목의 Need-by-date(출고일) 기준으로 계약/Spot 판정.
 * Need-by-date가 없으면 today(작성일)로 판정. 유효 계약이 여럿이면 단가 낮은 순으로 후보를 준다.
 */
function classify_(requests, contracts, today) {
  var byItem = {};
  contracts.forEach(function (c) { (byItem[c.item] = byItem[c.item] || []).push(c); });
  return requests.map(function (q) {
    var d = q.needBy || today;
    var all = byItem[q.item] || [];
    var inPeriod = function (c) { return (!c.start || c.start <= d) && (!c.end || d <= c.end); };
    var byPrice = function (a, b) { return (a.price || 0) - (b.price || 0); };
    var deals = all.filter(function (c) { return !isSpotMode_(c.priceMode); });          // LTA·3PP
    var spots = all.filter(function (c) { return isSpotMode_(c.priceMode); });           // SPOT 등록 행
    var valid = deals.filter(inPeriod).sort(byPrice);
    var spotPriced = spots.filter(function (c) { return c.price !== null && c.price !== '' && inPeriod(c); }).sort(byPrice);
    var res = { line: q.line, item: q.item, qty: q.qty, needBy: q.needBy, program: q.program,
      shipFrom: q.shipFrom || '', shelfLife: q.shelfLife || '', taxCode: q.taxCode || '', candidates: valid, warnings: [], registered: all.length > 0,
      reqDate: q.reqDate || '', reqMemo: q.reqMemo || '' };
    // 고를 수 있는 DB 단가 전부 (계약 + Spot 단가, 기본값이 맨 앞). 화면에서 다른 업체나 '견적 요청'으로 바꿀 수 있음
    res.alts = valid.concat(spotPriced).map(function (c) {
      var o = {}; Object.keys(c).forEach(function (k) { o[k] = c[k]; });
      o.deadline = poDeadline_(q.needBy, c.leadtime, q.shipFrom || c.shipFrom, today);   // 발주 마감일
      return o;
    });
    var ref0 = all[0];
    if (ref0) { res.desc = ref0.desc; res.qpl = ref0.qpl; res.uom = ref0.uom; res.material = ref0.material; }
    if (valid.length) {
      // 계약 → 계약 구매내역서
      res.status = '계약'; res.route = 'contract';
      res.reason = valid.length > 1 ? '유효 계약 ' + valid.length + '건 — 업체 선택 필요' : '';
      res.warnings = needByWarnings_(q, valid[0], today);
      if (valid[0].price === null || valid[0].price === undefined || valid[0].price === '') res.warnings.unshift('자재정보에 계약 단가가 비어 있음 — 단가를 채운 뒤 다시 판정하세요');
    } else if (spotPriced.length) {
      // SPOT 인데 DB에 단가가 있음 → 견적 없이 Spot 구매내역서
      res.status = 'Spot'; res.route = 'spotPriced'; res.candidates = spotPriced;
      res.reason = 'Spot · DB 단가 있음' + (spotPriced.length > 1 ? ' (' + spotPriced.length + '건 — 업체 선택 필요)' : '');
      res.warnings = needByWarnings_(q, spotPriced[0], today);
    } else {
      // 단가 없음 → 견적요청서
      res.status = 'Spot'; res.route = 'rfq';
      var last = deals.length ? deals.reduce(function (a, b) { return (b.end || 0) > (a.end || 0) ? b : a; }) : null;
      if (!all.length) res.reason = '계약 없음 · DB 미등록 자재';
      else if (last) {
        res.reason = last.end && last.end < d
          ? 'Need-by 시점 계약 만료 (' + last.supplier + ', ' + fmtDate_(last.end) + ' 종료)'
          : 'Need-by 시점 계약 시작 전 (' + last.supplier + ', ' + fmtDate_(last.start) + ' 시작)';
      } else res.reason = 'Spot 자재 · DB 단가 없음' + (spots.some(function (c) { return c.price !== null && c.price !== ''; }) ? ' (단가 기간 지남)' : '');
      // 계약 공백: 곧 시작하는 계약이 있으면 Need-by 를 옮기면 계약을 쓸 수 있음 · 끝난 계약 단가는 견적 적정성 참고
      var next = deals.filter(function (c) { return c.start && c.start > d; }).sort(function (a, b) { return a.start - b.start; })[0];
      if (next) res.warnings.push('Need-by 를 ' + fmtDate_(next.start) + ' 이후로 옮기면 ' + (next.priceMode || '계약') + ' (' + next.supplier + (next.price !== null && next.price !== '' ? ', ' + next.cur + ' ' + qtyText_(next.price) : '') + ') 적용 가능 — 사업부와 협의');
      var prevC = deals.filter(function (c) { return c.end && c.end < d && c.price !== null && c.price !== ''; }).sort(function (a, b) { return b.end - a.end; })[0];
      if (prevC) { res.refPrice = { price: prevC.price, cur: prevC.cur, supplier: prevC.supplier, end: fmtDate_(prevC.end), mode: prevC.priceMode }; res.warnings.push('끝난 계약 단가 참고: ' + prevC.cur + ' ' + qtyText_(prevC.price) + ' (' + prevC.supplier + ', ' + fmtDate_(prevC.end) + ' 종료) — 견적 단가 비교용'); }
      var ref = all[0];
      if (ref) { res.desc = ref.desc; res.qpl = ref.qpl; res.uom = ref.uom; res.material = ref.material; }
    }
    return res;
  });
}

/** 사업부 담당자 표기 다듬기: "김정환   차장" → "김정환 차장" */
function normPerson_(s) { return String(s || '').replace(/\s+/g, ' ').trim().slice(0, 40); }
/** "이름 직급" 형식인지 (예: 김정환 차장, 남궁민수 대리) */
function isPersonFormat_(s) { return /^[가-힣]{2,5} [가-힣A-Za-z]{1,10}$/.test(normPerson_(s)); }

/** 드라이브 폴더 주소나 ID에서 폴더 ID만 뽑는다. 없으면 '' */
function parseFolderId_(s) {
  s = String(s || '').trim();
  var m = s.match(/\/folders\/([\w-]{10,})/) || s.match(/[?&]id=([\w-]{10,})/) || s.match(/^([\w-]{10,})$/);
  return m ? m[1] : '';
}

/* ------------------------------------------------------------------
 * 입력용 시트 (엑셀·구글 시트에서 복사해 웹앱 표에 붙여넣기)
 * 열 순서는 웹앱 입력 표와 같다.
 * ------------------------------------------------------------------ */
var INPUT_SHEET = {
  TAB: '소요제기 입력', GUIDE: '사용 방법',
  COLUMNS: [
    // [머리글, 필수, 설명, 예시, 표시 형식, 너비(px)]
    ['Item', '필수', '자재정보의 품번', 'KERC00053', '@', 140],
    ['수량', '필수', '숫자만 (쉼표 가능)', '50', '#,##0.##', 70],
    ['Need-by', '필수', '출고 필요일. 계약 여부를 이 날짜로 판정합니다', '2027-06-10', 'yyyy-mm-dd', 100],
    ['Program', '선택', '비우면 구매내역서에 노란 칸으로 남습니다', '787AB / 737WL', '@', 180],
    ['Shelf Life', '선택', '비우면 자재정보 값을 씁니다', '12MM', '@', 100],
    ['Ship', '선택', 'Air 또는 Ocean. 비우면 자재정보 값을 씁니다', 'Ocean', '@', 80],
    ['Tax', '선택', 'Tax Code', '1', '@', 60]
  ]
};

/** 붙여넣은 첫 줄이 입력용 시트 머리글인지 (Item 으로 시작) */
function isInputHeader_(cells) { return /^item$/i.test(String((cells || [])[0] || '').trim()); }

/** 구매내역서 파일 이름: 작업자가 적은 이름(다듬어서) 또는 "yymmdd 구매내역서_업체_업체" */
function purchaseFileName_(custom, base, suppliers) {
  var n = String(custom || '').replace(/[\u0000-\u001f]/g, ' ').replace(/\s+/g, ' ').trim().slice(0, 150);
  return n || fmtDate_(base).replace(/-/g, '').slice(2) + ' 구매내역서_' + suppliers.join('_');
}

/**
 * 업체정보 탭 읽기: 머리글(업체명·이메일)을 상위 10행에서 찾는다. 한 업체가 여러 줄이어도 되고, 한 칸에 ; , 로 여러 주소도 됨
 * 반환: [{name, emails:[...]}] (처음 나온 순서)
 */
/** 업체정보 탭 머리글 위치: 업체명·이메일 (+ SUPPLIER 정식 이름 · SITE). 10행 안에서 찾음 */
function vendorCols_(values) {
  for (var r = 0; r < Math.min(values.length, 10); r++) {
    var cn = -1, ce = -1, cs = -1, ct = -1, alt = -1, cc = -1, cg = -1;
    values[r].forEach(function (h, c) {
      var k = headerKey_(h);
      if (cn < 0 && (k === '업체명' || k === '업체' || k === 'vendor')) cn = c;
      if (ce < 0 && (k === '이메일' || k === 'email' || k === 'e메일' || k === 'mail')) ce = c;
      if (k === 'supplier' || k === '공급사' || k === '정식명') { if (cs < 0) cs = c; if (alt < 0) alt = c; }
      if (ct < 0 && (k === 'site' || k === '사이트')) ct = c;
      if (cc < 0 && (k === 'contact' || k === '담당자' || k === '연락처')) cc = c;
      if (cg < 0 && VENDOR_CAT_HEADS.indexOf(k) >= 0) cg = c;   // 물종 (자주 견적을 주는 물종, 쉼표로 여러 개)
    });
    if (cn < 0 && alt >= 0) { cn = alt; cs = -1; }   // 업체명 열이 없고 SUPPLIER 만 있으면 그것이 업체명
    if (cn >= 0 && ce >= 0) return { hr: r, cn: cn, ce: ce, cs: cs === cn ? -1 : cs, ct: ct, cc: cc, cg: cg, width: values[r].length };
  }
  return { hr: -1, cn: 0, ce: 1, cs: -1, ct: -1, cc: -1, cg: -1, width: 2 };   // 머리글이 없으면 A 업체명 · B 이메일
}
/* 업체 물종: 업체정보 탭 '물종' 열에 쉼표로 (예: Chemical, Process). 한 업체가 여러 줄이면 모두 합침
   정해 둔 이름은 대소문자 · 띄어쓰기 · 하이픈을 무시하고 맞춤 (non-metal → Non Metal), 그 밖의 이름은 적은 대로 */
var VENDOR_CATS = ['Chemical', 'Hardware', 'Metal', 'Non Metal', 'Composite', 'Process'];
var VENDOR_CAT_HEADS = ['물종', '물종구분', '견적물종', '자재구분', 'category', 'categories', 'materialtype', 'commodity'];
function parseCats_(text) {
  var out = [];
  String(text == null ? '' : text).split(/[,;/\n·|]+/).forEach(function (t) {
    t = t.replace(/\s+/g, ' ').trim();
    if (!t) return;
    var hit = VENDOR_CATS.filter(function (c) { return headerKey_(c) === headerKey_(t); })[0] || t;
    if (!out.some(function (x) { return headerKey_(x) === headerKey_(hit); })) out.push(hit);
  });
  return out;
}
function catsText_(cats) { return parseCats_((cats || []).join(',')).join(', '); }

/** 업체 목록 [{name, emails:[...], people:[{email, contact}]}] — 메일 초안에서 업체·담당자별로 고름 */
function parseVendors_(values) {
  var k = vendorCols_(values);
  var map = {}, order = [], cats = {};
  values.slice(k.hr + 1).forEach(function (row) {
    var name = String(row[k.cn] || '').trim();
    var mails = String(row[k.ce] || '').split(/[;,\s]+/).filter(function (m) { return /^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(m); });
    if (!name || !mails.length) return;
    var contact = k.cc >= 0 ? String(row[k.cc] == null ? '' : row[k.cc]).trim() : '';
    if (!map[name]) { map[name] = []; order.push(name); cats[name] = []; }
    if (k.cg >= 0) parseCats_(row[k.cg]).forEach(function (c) { if (cats[name].indexOf(c) < 0) cats[name].push(c); });
    mails.forEach(function (m) { if (!map[name].some(function (p) { return p.email === m; })) map[name].push({ email: m, contact: contact }); });
  });
  return order.map(function (n) { return { name: n, emails: map[n].map(function (p) { return p.email; }), people: map[n], cats: cats[n] }; });
}

/**
 * 업체정보 탭에 넣을 한 줄. o = {name, email, contact, supplier, site, isNew}
 * 기존 업체(isNew 아님)는 같은 업체명(대소문자·띄어쓰기 무시)이 있어야 하고 SUPPLIER·SITE 는 기존 값을 이어 씀.
 * 새 업체는 같은 이름이 없어야 함. 같은 업체에 같은 이메일이 있으면 오류
 */
function vendorRow_(values, o) {
  var k = vendorCols_(values), name = String(o.name || '').trim(), email = String(o.email || '').trim().toLowerCase();
  if (!name) throw new Error('업체명을 적어 주세요.');
  if (!/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(email)) throw new Error('이메일 주소를 확인해 주세요.');
  var rows = values.slice(k.hr + 1), same = rows.filter(function (r) { return vendorKey_(r[k.cn]) === vendorKey_(name); });
  if (o.isNew && same.length) throw new Error('"' + name + '"은(는) 이미 등록된 업체입니다. 기존 업체에 연락처 추가를 쓰세요.');
  if (!o.isNew && !same.length) throw new Error('"' + name + '" 업체를 찾지 못했습니다.');
  if (same.some(function (r) { return String(r[k.ce] || '').toLowerCase().split(/[;,\s]+/).indexOf(email) >= 0; })) throw new Error(email + ' 은(는) 이미 ' + name + ' 연락처에 있습니다.');
  var first = same[0] || [], pick = function (col, v) { return col < 0 ? '' : String(v || '').trim() || String(first[col] == null ? '' : first[col]).trim(); };
  var width = Math.max(k.width, Math.max(k.cn, k.ce, k.cs, k.ct, k.cc, k.cg) + 1), row = [];
  for (var i = 0; i < width; i++) row.push('');
  row[k.cn] = same.length ? String(first[k.cn]).trim() : name;   // 기존 업체는 표기 그대로
  row[k.ce] = email;
  if (k.cs >= 0) row[k.cs] = pick(k.cs, o.supplier);
  if (k.ct >= 0) row[k.ct] = pick(k.ct, o.site);
  if (k.cc >= 0) row[k.cc] = String(o.contact || '').trim();
  if (k.cg >= 0) row[k.cg] = o.cats ? catsText_(o.cats) : same.length ? catsText_(parseCats_(first[k.cg])) : '';   // 기존 업체 연락처는 그 업체 물종을 이어 씀
  return row;
}

/**
 * 새 줄을 넣을 자리 (1부터 센 시트 행 번호: 이 행 바로 아래에 넣음).
 * 기존 업체 연락처는 그 업체 마지막 줄 바로 아래 → 같은 업체 줄이 흩어지지 않음.
 * 새 업체는 업체명·이메일이 적힌 마지막 줄 아래 (오른쪽 먼 칸의 메모 등은 무시)
 */
function vendorInsertAt_(values, o) {
  var k = vendorCols_(values), key = vendorKey_(o && o.name), last = Math.max(k.hr, 0), lastSame = -1;
  for (var i = k.hr + 1; i < values.length; i++) {
    var r = values[i];
    if (String(r[k.cn] == null ? '' : r[k.cn]).trim() || String(r[k.ce] == null ? '' : r[k.ce]).trim()) last = i;
    if (!(o && o.isNew) && key && vendorKey_(r[k.cn]) === key) lastSame = i;
  }
  return (lastSame >= 0 ? lastSame : last) + 1;
}
/** 업체명 → {supplier: SUPPLIER(정식 이름), site: SITE}. 한 업체 여러 줄이면 처음 채워진 값 */
function vendorInfo_(values) {
  var k = vendorCols_(values), out = {};
  values.slice(k.hr + 1).forEach(function (row) {
    var name = String(row[k.cn] || '').trim();
    if (!name) return;
    var key = vendorKey_(name), o = out[key] = out[key] || { supplier: '', site: '' };
    if (!o.supplier && k.cs >= 0) o.supplier = String(row[k.cs] == null ? '' : row[k.cs]).trim();
    if (!o.site && k.ct >= 0) o.site = String(row[k.ct] == null ? '' : row[k.ct]).trim();
  });
  return out;
}
/** 업체 이름 비교용 (대소문자·띄어쓰기 무시) */
function vendorKey_(name) { return String(name || '').replace(/\s+/g, '').toLowerCase(); }
function vendorOf_(info, name) { return (info || {})[vendorKey_(name)] || { supplier: '', site: '' }; }

/* ------------------------------------------------------------------
 * 신규 자재 등록
 * ------------------------------------------------------------------ */
var PRICE_MODES = ['LTA', '3PP', 'SPOT'];
function isSpotMode_(m) { return /^spot$/i.test(String(m || '').trim()); }

/** 시트 머리글 → 내부 키 (모르는 머리글은 'x:머리글') */
function keyForHeader_(h) {
  var hk = headerKey_(h);
  if (!hk) return '';
  var found = '';
  Object.keys(MASTER_COLUMNS).forEach(function (k) {
    if (!found && MASTER_COLUMNS[k].some(function (a) { return headerKey_(a) === hk; })) found = k;
  });
  return found || 'x:' + String(h).trim();
}

/**
 * 등록 값 검사. rec: {item, priceMode, supplier, price, cur, start, end, moq, ... , 'x:머리글': 값}
 * 반환: {errors: [...], rec: 정리된 값(날짜는 Date, 숫자는 Number)}
 */
/* SPOT 신규 자재는 UOM · Description · Type(시트에 열이 있으면) 만 적음 (QPL 선택) */
var SPOT_FIELDS = ['item', 'priceMode', 'uom', 'qpl', 'desc'];
function isTypeKey_(k) { return /^x:\s*type$/i.test(String(k || '')); }
function validateNewItem_(rec, contracts, typeKey) {
  var e = [], out = {};
  Object.keys(rec || {}).forEach(function (k) { out[k] = typeof rec[k] === 'string' ? rec[k].trim() : rec[k]; });
  out.item = itemKey_(rec.item);
  out.priceMode = String(rec.priceMode || '').trim().toUpperCase();
  out.supplier = String(rec.supplier || '').trim();
  out.cur = String(rec.cur || '').trim().toUpperCase();
  var isDeal = out.priceMode === 'LTA' || out.priceMode === '3PP';

  if (!out.item) e.push('Item을 입력해 주세요.');
  if (PRICE_MODES.indexOf(out.priceMode) < 0) e.push('계약 구분을 LTA, 3PP, SPOT 중에서 골라 주세요.');
  var hasPrice = rec.price !== undefined && rec.price !== null && String(rec.price).trim() !== '';
  out.price = hasPrice ? toNumber_(rec.price) : '';
  if (hasPrice && out.price === null) e.push('단가는 숫자로 입력해 주세요.');
  out.start = toDate_(rec.start) || '';
  out.end = toDate_(rec.end) || '';
  if (rec.start && !out.start) e.push('계약시작 날짜 형식을 확인해 주세요.');
  if (rec.end && !out.end) e.push('계약종료 날짜 형식을 확인해 주세요.');
  if (isDeal) {
    if (!out.supplier) e.push('LTA·3PP는 업체명이 필요합니다.');
    if (!hasPrice) e.push('LTA·3PP는 단가가 필요합니다.');
    if (!out.cur) e.push('LTA·3PP는 통화(CUR)가 필요합니다.');
    if (!out.start || !out.end) e.push('LTA·3PP는 계약시작과 계약종료가 필요합니다.');
  }
  if (out.priceMode === 'SPOT') {
    if (!String(out.uom || '').trim()) e.push('SPOT은 UOM이 필요합니다.');
    if (!String(out.desc || '').trim()) e.push('SPOT은 Description이 필요합니다.');
    if (typeKey && !String(out[typeKey] || '').trim()) e.push('SPOT은 Type이 필요합니다.');
  }
  if (out.start && out.end && out.start > out.end) e.push('계약종료가 계약시작보다 빠릅니다.');
  var moqN = toNumber_(rec.moq);
  if (moqN !== null && /^[\d,.\s]+$/.test(String(rec.moq))) out.moq = moqN;

  if (out.item && !e.length) {
    (contracts || []).forEach(function (c) {
      if (c.item !== out.item || c.supplier.toUpperCase() !== out.supplier.toUpperCase()) return;
      if (isDeal && !isSpotMode_(c.priceMode) && (!c.end || out.start <= c.end) && (!c.start || c.start <= out.end)) {
        e.push('같은 업체·기간에 겹치는 계약이 이미 있습니다 (자재정보 ' + c.row + '행).');
      }
      if (!isDeal && isSpotMode_(c.priceMode)) e.push('같은 업체로 이미 SPOT 등록되어 있습니다 (자재정보 ' + c.row + '행).');
    });
  }
  return { errors: e, rec: out };
}

/** 머리글 목록(시트 열 순서)과 정리된 값으로 시트 한 행을 만든다. 머리글 없는 열은 '' */
function newItemRow_(headers, rec) {
  return headers.map(function (h) {
    var k = keyForHeader_(h);
    if (!k) return '';
    var v = rec[k];
    return v === undefined || v === null ? '' : v;
  });
}

/** 화면 Item 안내용 목록: [Item, Description, Ship From, 계약 구분들('LTA/SPOT'), Shelf Life] (Item 순) */
function itemIndex_(contracts) {
  var items = {};
  contracts.forEach(function (c) {
    var x = items[c.item] = items[c.item] || { desc: '', ship: '', shelf: '', modes: [] };
    if (!x.desc && c.desc) x.desc = c.desc;
    if (!x.ship && c.shipFrom) x.ship = c.shipFrom;
    if (!x.shelf && c.shelfLife) x.shelf = c.shelfLife;
    x.modes = uniq_(x.modes.concat([c.priceMode.toUpperCase()]));
  });
  return Object.keys(items).sort().map(function (k) {
    var x = items[k];
    return [k, x.desc, x.ship, x.modes.join('/'), x.shelf];
  });
}

/** 구매내역서에 들어갈 업체·통화별 요약 (L/I 순서 = 업체 등장 순서). */
function summarize_(lines) {
  var groups = [], map = {};
  lines.forEach(function (l) {
    var k = l.supplier + '|' + l.cur;
    if (!map[k]) {
      map[k] = { supplier: l.supplier, cur: l.cur, priceMode: l.priceMode, count: 0, qty: 0, amount: 0, materials: {} };
      groups.push(map[k]);
    }
    var g = map[k];
    g.count++;
    g.qty += l.qty;
    g.amount += l.qty * (l.price || 0);
    if (l.material) g.materials[l.material] = (g.materials[l.material] || 0) + 1;
  });
  groups.forEach(function (g) {
    var mats = Object.keys(g.materials).sort(function (a, b) { return g.materials[b] - g.materials[a]; });
    g.mainMaterial = mats[0] || '';
  });
  return groups;
}

/* ------------------------------------------------------------------
 * 구매내역서 작성 계획
 * 템플릿(templates/구매내역서_템플릿.xlsx)을 복사한 뒤 아래 작업 목록(ops)을 그대로 적용한다.
 * Apps Script(applyPlan_)와 테스트용 파이썬 도구가 같은 목록을 쓰므로 결과가 같다.
 *
 * op 종류
 *   fmt    {s, r, from, c1, c2}       _proto 탭 from행의 c1..c2 서식을 s탭 r행에 복사
 *   cellFmt{s, r, c, fs, fr, fc}      fs탭 (fr,fc) 셀 서식을 (r,c)에 복사
 *   set    {s, r, c, v}               값. '='로 시작하면 수식, {date:'yyyy-mm-dd'}는 날짜
 *   nf     {s, r, c, f}               표시 형식
 *   bg     {s, r, c, color}
 *   merge  {s, r1, c1, r2, c2} / unmerge (같은 인자)
 *   height {s, r, pt}
 *   bottom {s, r, c1, c2}             아래 테두리(얇은 선)
 *   list   {s, r1, r2, c, items}      드롭다운
 *   freeze {s, rows, cols}
 *   width  {s, c, px}                열 너비(픽셀)
 * ------------------------------------------------------------------ */
var TPL = {
  SUMMARY: '구매요약', DETAIL: '구매세부내역', SCHEDULE: '구매일정', CONFIRM: '사업부 담당 확인', PROTO: '_proto',
  // _proto 탭 행 번호
  P_S_VENDOR: 1, P_S_CUR: 2, P_S_TOTAL: 3, P_S_NOTE: 4,
  P_D_DATE: 11, P_D_RATE: 12, P_D_TTL: 13, P_D_TTLKRW: 14, P_D_TOTAL: 15, P_D_SPACER: 16, P_D_HEAD: 17, P_D_DATA: 18,
  D_LAST: 23,   // 구매세부내역 마지막 열: T Need-by Date · U 수량 · V SUPPLIER · W SITE
  MOQ_FILL: '#fce4d6', DIFF_FILL: '#fde4e1',   // 수량 칸: MOQ 미달(주황) · 소요제기와 다름(빨강)
  FILL: '#fff2cc'
};

/**
 * 구매일정 막대. 칸 단위는 반 달(0 = 작성일 달 전반), 12개월 = 24칸.
 * 사용자가 화면에서 줄마다 끌어서 기간을 고른다. 고르지 않은 줄은 {start:0, len:0} (시트에서 빈 줄).
 * SCHEDULE_EXAMPLE 은 화면의 "예시로 채우기"와, 화면이 일정을 보내지 않았을 때(이전 화면) 쓴다.
 */
var SCHEDULE_TASKS = ['현 재고+Open PO', 'PO Coverage', '품의 및 PR/PO', '업체생산 L/T', '운송, 통관, 검사'];
var SCHEDULE_EXAMPLE = [{ start: 0, len: 9 }, { start: 8, len: 10 }, { start: 0, len: 1 }, { start: 1, len: 6 }, { start: 7, len: 1 }];
var SCHEDULE_SLOTS = 24;
var SCHEDULE_COL_PX = 23;   // 구매일정 반 달 칸 너비(픽셀)
var SCHEDULE_COLORS = ['#cccccc', '#fff2cc', '#fff2cc', '#fff2cc', '#fff2cc'];

var SCHEDULE_MONTHS = { MIN: 12, MAX: 36 };   // 구매일정 표시 개월 (기본 12, 리드타임이 긴 Metal·HW 는 늘림)
/** schedule: 막대 배열(예전) 또는 {months, bars} → 표시 개월 수 */
function schedMonths_(schedule) {
  var m = Math.round(Number(schedule && !Array.isArray(schedule) ? schedule.months : 0));
  return m > 0 ? Math.max(SCHEDULE_MONTHS.MIN, Math.min(SCHEDULE_MONTHS.MAX, m)) : SCHEDULE_MONTHS.MIN;
}
/** 한 달을 몇 칸으로 나누는지: 2 = 반 달(기본), 4 = 0.25개월, 1 = 분기 보기(한 칸 = 한 달) */
function schedUnit_(schedule) { return schedQtr_(schedule) ? 1 : schedule && !Array.isArray(schedule) && Number(schedule.unit) === 4 ? 4 : 2; }
/** 막대 길이(칸) → 'n.nM' (반 달 칸은 소수 한 자리, 0.25개월 칸은 두 자리, 분기 보기 달 칸은 정수) */
function schedLen_(len, unit) { return unit === 1 ? len + 'M' : (len / unit).toFixed(unit === 4 ? 2 : 1) + 'M'; }
var SCHEDULE_YEARS = { MIN: 1, MAX: 5 };   // 분기 보기 표시 연수
/** 분기 보기: 작성일이 든 분기부터 표시 연수 × 4 분기, 분기마다 3칸(달) */
function schedQtr_(schedule) { return !!(schedule && !Array.isArray(schedule) && schedule.q); }
function schedYears_(schedule) {
  var y = Math.round(Number(schedule && schedule.years));
  return y > 0 ? Math.max(SCHEDULE_YEARS.MIN, Math.min(SCHEDULE_YEARS.MAX, y)) : 1;
}
/** 일정 칸 구조: q 분기 보기 · P 머리글 한 칸(달 또는 분기)의 칸 수 · groups 머리글 칸 수 · slots 전체 칸 · start 첫 칸의 달(1일) */
function schedGeom_(schedule, base) {
  var b = base ? new Date(base.getFullYear(), base.getMonth(), 1) : null;
  if (schedQtr_(schedule)) {
    var Y = schedYears_(schedule);
    return { q: true, P: 3, unit: 1, groups: 4 * Y, slots: 12 * Y, start: b && new Date(b.getFullYear(), b.getMonth() - b.getMonth() % 3, 1) };
  }
  var M = schedMonths_(schedule), P = schedUnit_(schedule);
  return { q: false, P: P, unit: P, groups: M, slots: M * P, start: b };
}
/** 화면에서 받은 막대 값 검사·보정. len 0 = 비어 있음. slots = 표시 개월 × 2 */
function normSchedule_(sched, slots) {
  slots = slots || SCHEDULE_SLOTS;
  if (sched && !Array.isArray(sched)) sched = sched.bars;
  if (!sched) sched = SCHEDULE_EXAMPLE;
  return SCHEDULE_TASKS.map(function (t, i) {
    var x = sched[i] || {};
    var start = Math.round(Number(x.start)), len = Math.round(Number(x.len));
    if (!(len > 0) || isNaN(start)) return x.none ? { start: 0, len: 0, none: true } : { start: 0, len: 0 };   // none: 기간 없음 (예: 신규 자재라 재고 · Open PO 없음 → L/T 칸에 -)
    start = Math.max(0, Math.min(slots - 1, start));
    return { start: start, len: Math.max(1, Math.min(slots - start, len)) };
  });
}

var CUR_FMT = { USD: '[$$]#,##0.00', EUR: '[$€]#,##0.00', SGD: '"S$"#,##0.00', JPY: '[$¥]#,##0', KRW: '[$₩-412]#,##0' };
function curFmt_(cur) { return CUR_FMT[cur] || '#,##0.00'; }

function colA_(n) { var s = ''; while (n) { var m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = (n - m - 1) / 26; } return s; }

function rateNote_(curs, rates, base) {
  return '※ 적용환율: ' + curs.map(function (c) {
    var v = Number(rates[c]);
    return 'KRW ' + v.toFixed(2).replace(/\B(?=(\d{3})+(?!\d))/g, ',') + '/' + c;
  }).join(', ') + ' (' + fmtDate_(base).replace(/-/g, '/') + ' 기준)';
}

/** 재요청 메일 제목: '[Reminder] ' + 원래 제목 (회신 기한을 바꾸면 (due m/d) 도 바꿈) */
function remindTitle_(title, newDue) {
  var t = String(title || '').replace(/^\[Reminder\]\s*/i, '');
  var d = dueText_(newDue);
  if (d) t = /\(due [^)]*\)/i.test(t) ? t.replace(/\(due [^)]*\)/i, '(due ' + d + ')') : t + ' (due ' + d + ')';
  return '[Reminder] ' + t;
}

/**
 * 중복 소요제기: 진행 중 기록(모든 담당자)에 같은 Item 이 있으면 {item: [{title, owner, created, mine}]}
 * records: rowToRecord_ 결과 목록, me: 내 이메일
 */
function openItemIndex_(records, me) {
  var out = {};
  (records || []).forEach(function (r) {
    var seen = {};
    (r.items || []).concat(r.fixed || []).forEach(function (it) {
      var k = itemKey_(it && it.item);
      if (!k || seen[k]) return;
      seen[k] = 1;
      (out[k] = out[k] || []).push({ title: r.title, owner: r.owner, created: r.created, mine: r.owner === me, kind: r.kind });
    });
  });
  return out;
}

/** 견적요청서 rec 의 품목(Item 원래 표기) → 다른 진행 중 기록 목록. 없는 품목은 빠짐 */
function dupsFor_(rec, others, me) {
  var idx = openItemIndex_(others, me), out = {};
  (rec.items || []).forEach(function (it) {
    var k = itemKey_(it && it.item);
    if (k && idx[k]) out[it.item] = idx[k].slice(0, 5);
  });
  return out;
}

/** 1234.5 → '1,234.5' */
function qtyText_(n) {
  var x = Number(n);
  if (!isFinite(x)) return String(n == null ? '' : n);
  var p = String(Math.round(x * 10000) / 10000).split('.');
  return p[0].replace(/\B(?=(\d{3})+(?!\d))/g, ',') + (p[1] ? '.' + p[1] : '');
}
/** Need-by 날짜만 줄마다 · 수량만 줄마다 (Need-by 칸과 수량 칸을 나눠 같은 줄끼리 짝) */
function needDates_(needs) { return (needs || []).map(function (x) { var d = toDate_(x.needBy); return d ? fmtDate_(d) : 'ASAP'; }).join('\n'); }
function needQtys_(needs) { return (needs || []).map(function (x) { return qtyText_(x.qty); }).join('\n'); }
/** Need-by 여러 건 → '2027-05-14(500)\n2027-06-20(600)' (한 건이면 날짜만) */
function needsText_(needs) {
  needs = needs || [];
  if (needs.length < 2) return needs[0] && needs[0].needBy ? fmtDate_(toDate_(needs[0].needBy)) : '';
  return needs.map(function (x) { var d = toDate_(x.needBy); return (d ? fmtDate_(d) : 'ASAP') + '(' + qtyText_(x.qty) + ')'; }).join('\n');
}

/** 구매세부내역 비고: 업체별 비고 + '발주 마감 yyyy-mm-dd' (가장 이른 Need-by 기준, 리드타임을 알 때) */
function remarkWithDeadline_(l) {
  var need = (l.needs && l.needs.length ? l.needs[0].needBy : l.needBy), d = poDeadline_(need, l.leadtime, l.shipFrom);
  return [String(l.remark || '').trim(), d ? '발주 마감 ' + d.date : ''].filter(String).join('\n');
}

/**
 * 계약 구매내역서: 같은 자재·같은 계약 단가(자재정보 같은 행)는 Need-by 가 달라도 한 줄로.
 * qty 합계, needBy 가장 이른 날, needs [{needBy, qty}] 날짜순, Program 은 겹치지 않게 이어 붙임.
 * (Need-by 연도에 따라 단가가 다른 계약이면 행이 달라 따로 남음)
 */
function mergePurchaseLines_(lines) {
  var out = [], at = {};
  lines.forEach(function (l) {
    var key = [l.item, l.row, l.supplier, l.cur, l.price].join('|'), g = out[at[key]];
    if (!g) {
      g = {};
      Object.keys(l).forEach(function (k) { g[k] = l[k]; });
      g.needs = []; g.qty = 0; g.programs = [];
      at[key] = out.length; out.push(g);
    }
    g.qty += Number(l.qty) || 0;
    g.needs.push({ needBy: l.needBy, qty: Number(l.qty) || 0 });
    if (l.program && g.programs.indexOf(l.program) < 0) g.programs.push(l.program);
    ['shipFrom', 'shelfLife', 'taxCode'].forEach(function (k) { if ((g[k] === '' || g[k] == null) && l[k] !== '' && l[k] != null) g[k] = l[k]; });
  });
  out.forEach(function (g) {
    g.needs.sort(function (a, b) { var x = toDate_(a.needBy), y = toDate_(b.needBy); return (x ? +x : Infinity) - (y ? +y : Infinity); });
    g.needBy = g.needs[0].needBy;
    g.program = g.programs.join(', ');
    delete g.programs;
  });
  return out;
}

/**
 * 하나로 만들기: 견적요청서 기록에 붙여 둔 계약·Spot 단가 줄(mergePurchaseLines_ 결과) → Spot 견적 구매내역서 품목.
 * 견적종합에 계약 업체 한 줄로 미리 선정 (업체선정사유 LTA·3PP, Spot 단가는 Sole source)
 */
/* ------------------------------------------------------------------
 * 업체 성적표 · 견적 업체 추천
 *   records: 견적요청서 기록들(진행 중 + 완료, 모든 담당자) — 업체 이름과 숫자만 내보냄
 *   history: 구매이력 탭 값(머리글 포함, 선택), onlyItems: 이 자재들만 셈 (추천)
 *   업체별 {name, requested(견적요청 건), replied(회신 건), quoted(견적 낸 자재 수), lowest(최저가 자재 수, 견적 2곳 이상일 때),
 *           selected(선정), bought(구매이력), ltWeeks(평균 L/T 주), last(마지막 요청일), items: [자재]}
 * ------------------------------------------------------------------ */
function vendorStats_(records, history, onlyItems) {
  var want = null, st = {};
  if (onlyItems) { want = {}; onlyItems.forEach(function (i) { if (itemKey_(i)) want[itemKey_(i)] = 1; }); }
  var get = function (name) {
    var k = vendorKey_(name);
    return st[k] || (st[k] = { name: String(name).trim(), requested: 0, replied: 0, quoted: 0, lowest: 0, selected: 0, bought: 0, ltSum: 0, ltN: 0, last: '', items: {} });
  };
  var priceOf = function (p) { var n = toNumber_(p && p.price); return p && !p.noReply && n !== null && n > 0 ? n : null; };
  (records || []).forEach(function (rec) {
    if (!rec || rec.kind !== '견적요청서' || !(rec.vendors || []).length) return;
    var q = rec.quote || {}, qi = q.items || [], rates = q.rates || {}, noReply = q.noReply || {};
    var lines = quoteLines_(qi).filter(function (l) { var it = (rec.items || [])[l.at]; return it && (!want || want[itemKey_(it.item)]); });
    var idx = (rec.items || []).map(function (it, i) { return !want || want[itemKey_(it && it.item)] ? i : -1; }).filter(function (i) { return i >= 0; });
    if (!idx.length) return;
    var day = String(rec.created || '').slice(0, 10);
    rec.vendors.forEach(function (v) {
      var s = get(v);
      s.requested++;
      if (day > s.last) s.last = day;
      if (!noReply[v] && lines.some(function (l) { var p = l.x.quotes && l.x.quotes[v]; return p && !p.noReply && String(p.price == null ? '' : p.price).trim(); })) s.replied++;
    });
    lines.forEach(function (l) {
      var qs = l.x.quotes || {}, code = itemKey_(rec.items[l.at].item), krw = {};
      Object.keys(qs).forEach(function (v) {
        if (noReply[v]) return;
        var p = qs[v], n = priceOf(p);
        if (n === null) return;
        var s = get(v);
        s.quoted++; s.items[code] = 1;
        if (p.sel) s.selected++;
        var ld = leadDays_(p.lt, true);
        if (ld !== null) { s.ltSum += ld; s.ltN++; }
        var cur = String(p.cur || 'KRW').toUpperCase(), rate = cur === 'KRW' ? 1 : toNumber_(rates[cur]);
        if (rate) krw[v] = n * rate;
      });
      var vs = Object.keys(krw);
      if (vs.length < 2) return;
      var min = Math.min.apply(null, vs.map(function (v) { return krw[v]; }));
      vs.forEach(function (v) { if (krw[v] === min) get(v).lowest++; });
    });
  });
  (history || []).slice(1).forEach(function (r) {
    var code = itemKey_(r[2]);
    if (!code || !String(r[4] || '').trim() || (want && !want[code])) return;
    var s = get(r[4]);
    s.bought++; s.items[code] = 1;
  });
  return Object.keys(st).map(function (k) {
    var s = st[k];
    return { name: s.name, requested: s.requested, replied: s.replied, quoted: s.quoted, lowest: s.lowest, selected: s.selected, bought: s.bought,
      replyRate: s.requested ? Math.round(s.replied / s.requested * 100) : null, ltWeeks: s.ltN ? Math.round(s.ltSum / s.ltN / 7 * 10) / 10 : null,
      last: s.last, items: Object.keys(s.items).sort() };
  }).sort(function (a, b) { return (b.lowest * 3 + b.bought * 2 + b.quoted) - (a.lowest * 3 + a.bought * 2 + a.quoted) || a.name.localeCompare(b.name); });
}

/** 견적에서 선정한 업체 (없으면 '') */
function selectedVendor_(it) {
  var qs = it.quotes || {};
  return Object.keys(qs).filter(function (k) { return qs[k] && qs[k].sel; })[0] || '';
}
/** 견적 구매내역서 품목의 발주 마감일: 선정한 업체의 L/T(숫자만이면 주) 기준, 계약 품목은 계약 L/T */
function spotDeadline_(it) {
  var nb = (it.parts && it.parts.length ? it.parts[0].needBy : it.needBy);
  if (it.fixed) return poDeadline_(nb, it.fixed.lt, it.shipFrom);
  var v = selectedVendor_(it);
  return v ? poDeadline_(nb, it.quotes[v].lt, it.shipFrom, null, true) : null;
}

/* ------------------------------------------------------------------
 * 진행 중 알림: 견적 회신 기한 · 발주 마감일
 *   rfq : 회신 기한(due)이 있고 아직 견적이 하나도 안 들어온 업체가 있을 때
 *   po  : PO 발행·입고 전인 구매내역서의 가장 이른 발주 마감일
 *   level: late(지남) · soon(회신 1일 · 발주 14일 이내) · ''
 * ------------------------------------------------------------------ */
var ALERT = { DUE_SOON: 1, PO_SOON: 14, DONE_STAGES: ['PO 발행', '입고'] };
function pendingVendors_(rec) {
  var q = rec.quote || {}, noReply = q.noReply || {}, items = q.items || [];
  var mailed = {}, anyMail = false;   // 메일을 보낸 업체만 (메일 없이 나중에 더한 업체는 회신 대기로 세지 않음)
  (rec.mails || []).forEach(function (m) { (m.vendors || []).forEach(function (v) { mailed[v] = 1; anyMail = true; }); });
  return (rec.vendors || []).filter(function (v) {
    if (noReply[v] || (anyMail && !mailed[v])) return false;
    return !items.some(function (x) { var p = x && x.quotes && x.quotes[v]; return p && !p.noReply && String(p.price == null ? '' : p.price).trim(); });
  });
}
/** 메일을 보낸 업체 중 일부 품목만 견적을 낸 업체 (NO BID 도 답으로 셈) — 재요청 대상 */
function partialVendors_(rec) {
  var q = rec.quote || {}, noReply = q.noReply || {}, lines = quoteLines_(q.items || []);
  var mailed = {}, anyMail = false;
  (rec.mails || []).forEach(function (m) { (m.vendors || []).forEach(function (v) { mailed[v] = 1; anyMail = true; }); });
  var keys = uniq_((rec.items || []).map(function (it, i) { return String(i); }));
  return (rec.vendors || []).filter(function (v) {
    if (noReply[v] || (anyMail && !mailed[v])) return false;
    var done = {};
    lines.forEach(function (l) { var p = l.x.quotes && l.x.quotes[v]; if (p && !p.noReply && String(p.price == null ? '' : p.price).trim()) done[String(l.at)] = 1; });
    var n = Object.keys(done).length;
    return n > 0 && n < keys.length;
  });
}
function recordAlert_(rec, today) {
  var t = toDate_(today), out = { level: '' };
  var days = function (d) { d = toDate_(d); return d && t ? Math.round((d - t) / 86400000) : null; };
  var lv = function (n, soon) { return n === null ? '' : n < 0 ? 'late' : n <= soon ? 'soon' : ''; };
  if (rec.replacedBy || rec.status === '대체됨') return out;   // 하나 더 만들어 대체된 구매내역서
  if (rec.kind === '견적요청서') {
    var pend = rec.draft ? pendingVendors_(rec) : [], part = rec.draft ? partialVendors_(rec) : [], due = toDate_(rec.due);
    if (due && (pend.length || part.length) && !rec.spotFile) {
      var n = days(due);
      out.due = { date: fmtDate_(due), days: n, pending: pend, partial: part, level: lv(n, ALERT.DUE_SOON) };
      out.level = out.due.level;
    }
  } else {
    var stage = (rec.po && rec.po.stage) || rec.status;
    if (ALERT.DONE_STAGES.indexOf(stage) < 0) {
      var ds = (rec.items || []).map(function (it) { return it && toDate_(it.deadline); }).filter(Boolean).sort(function (a, b) { return a - b; });
      if (ds.length) {
        var m = days(ds[0]), cnt = ds.filter(function (d) { return d - ds[0] === 0; }).length;
        out.po = { date: fmtDate_(ds[0]), days: m, count: cnt, level: lv(m, ALERT.PO_SOON) };
        out.level = out.po.level;
      }
    }
  }
  return out;
}

/* ------------------------------------------------------------------
 * 아침 요약 메일 (본인에게만, 평일 아침) — 급한 것이 없으면 보내지 않음
 *   records: 본인 진행 중 기록(alert 포함), expiring: expiringContracts_ 결과(30일)
 * ------------------------------------------------------------------ */
function digest_(records, expiring, today, url) {
  var e = function (s) { return String(s == null ? '' : s).replace(/[&<>"]/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]; }); };
  var dd = function (n) { return n === 0 ? 'D-day' : n > 0 ? 'D-' + n : 'D+' + (-n); };
  var rfq = [], po = [];
  (records || []).forEach(function (r) {
    var a = r.alert || recordAlert_(r, today);
    if (a.due && a.due.level) rfq.push({ r: r, a: a.due });
    if (a.po && a.po.level) po.push({ r: r, a: a.po });
  });
  var exp = (expiring || []).filter(function (c) { return c.days <= 30; });
  rfq.sort(function (x, y) { return x.a.days - y.a.days; });
  po.sort(function (x, y) { return x.a.days - y.a.days; });
  var count = rfq.length + po.length + exp.length;
  if (!count) return null;
  var sec = [], text = [];
  var li = 'margin:2px 0;font-family:Arial,sans-serif;font-size:10pt;';
  var block = function (title, rows, txt) {
    if (!rows.length) return;
    sec.push('<h3 style="font-family:Arial,sans-serif;font-size:11pt;margin:14px 0 4px">' + e(title) + ' (' + rows.length + ')</h3><ul style="margin:0;padding-left:18px">' +
      rows.map(function (h) { return '<li style="' + li + '">' + h + '</li>'; }).join('') + '</ul>');
    text.push('■ ' + title + ' (' + rows.length + ')');
    txt.forEach(function (s) { text.push(' - ' + s); });
    text.push('');
  };
  block('견적 회신 기한', rfq.map(function (x) {
    return '<b>' + e(dd(x.a.days)) + '</b> ' + e(x.r.title) + ' · 회신 기한 ' + e(x.a.date) + (x.a.pending.length ? ' · 미회신 ' + e(x.a.pending.join(', ')) : '') + ((x.a.partial || []).length ? ' · 일부 회신 ' + e(x.a.partial.join(', ')) : '');
  }), rfq.map(function (x) { return dd(x.a.days) + ' ' + x.r.title + ' · 회신 기한 ' + x.a.date + (x.a.pending.length ? ' · 미회신 ' + x.a.pending.join(', ') : '') + ((x.a.partial || []).length ? ' · 일부 회신 ' + x.a.partial.join(', ') : ''); }));
  block('발주 마감', po.map(function (x) {
    return '<b>' + e(dd(x.a.days)) + '</b> ' + e(x.r.title) + ' · 발주 마감 ' + e(x.a.date) + (x.a.count > 1 ? ' (' + x.a.count + '품목)' : '') + ' · 상태 ' + e((x.r.po && x.r.po.stage) || x.r.status);
  }), po.map(function (x) { return dd(x.a.days) + ' ' + x.r.title + ' · 발주 마감 ' + x.a.date; }));
  block('계약 만료 30일 이내', exp.map(function (c) {
    return '<b>' + e(dd(c.days)) + '</b> ' + e(c.item) + ' ' + e(c.mode) + ' · ' + e(c.supplier) + ' · ' + e(c.end) + ' 종료';
  }), exp.map(function (c) { return dd(c.days) + ' ' + c.item + ' ' + c.mode + ' · ' + c.supplier + ' · ' + c.end + ' 종료'; }));
  var subject = '[소요제기] ' + fmtDate_(toDate_(today)) + ' 확인할 일 ' + count + '건';
  var foot = url ? '<p style="' + li + 'margin-top:14px"><a href="' + e(url) + '">소요제기 사이트 열기</a> · 이 메일은 사이트 홈에서 끌 수 있습니다.</p>' : '';
  return { subject: subject, count: count, html: '<div>' + sec.join('') + foot + '</div>', text: text.join('\n') + (url ? '\n' + url : '') };
}

/* ------------------------------------------------------------------
 * 단가 이상 경고: 직전 구매(같은 통화)보다 ±30% 넘게 다르면
 * ------------------------------------------------------------------ */
var PRICE_JUMP = 0.3;
function priceJump_(price, cur, prev) {
  var p = toNumber_(price), q = prev ? toNumber_(prev.price) : null;
  if (p === null || q === null || q <= 0) return null;
  if (String(cur || '').trim().toUpperCase() !== String(prev.cur || '').trim().toUpperCase()) return null;
  var r = p / q - 1;
  return Math.abs(r) > PRICE_JUMP ? { pct: Math.round(r * 100), prev: q, cur: String(prev.cur).toUpperCase(), year: prev.year || '' } : null;
}

/* ------------------------------------------------------------------
 * 사업부 확인 요청 메일: 검토가 끝난 구매내역서를 사업부에 보내 날인을 부탁
 *   o: {title, url, name(보내는 사람), greeting?, body?}
 * ------------------------------------------------------------------ */
function confirmMail_(o, signatureHtml) {
  var e = function (s) { return String(s == null ? '' : s).replace(/[&<>"]/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]; }); };
  var name = String(o.name || '').trim();
  var hello = '안녕하십니까' + (name ? ' 자재구매 ' + name + '입니다' : '');
  var body = String(o.body || '해당 건 구매내역서 검토 후 날인 부탁드립니다').trim();
  var p = 'margin:0 0 14px;font-family:Arial,sans-serif;font-size:10pt;';
  var html = '<div><p style="' + p + '">' + e(hello) + '</p>' +
    body.split(/\n/).map(function (l) { return '<p style="' + p + '">' + (e(l) || '&nbsp;') + '</p>'; }).join('') +
    '<p style="' + p + '"><a href="' + e(o.url) + '">' + e(o.title) + '</a></p>' +
    '<p style="' + p + '">감사합니다</p>' + (signatureHtml ? '<div>' + signatureHtml + '</div>' : '') + '</div>';
  var text = [hello, '', body, '', o.title + ' (' + o.url + ')', '', '감사합니다'].join('\n');
  return { html: html, text: text };
}

function fixedSpotItem_(l) {
  var needs = (l.needs || [{ needBy: l.needBy, qty: l.qty }]).map(function (x) { return { qty: x.qty, needBy: x.needBy }; });
  return {
    item: l.item, name: l.product || l.desc || l.item, desc: l.desc || '', material: l.material || '', qpl: l.qpl || '', uom: l.uom || '',
    remark: '', qty: Number(l.qty) || 0, needBy: toDate_(needs[0] && needs[0].needBy), parts: needs, program: l.program || '', prev: {}, shipFrom: l.shipFrom || '', taxCode: l.taxCode || '',
    fixed: { vendor: l.supplier, price: l.price, cur: l.cur, lt: l.leadtime || '', moq: l.moq, mfg: l.product || '', reason: isSpotMode_(l.priceMode) ? 'Sole source' : (l.priceMode || '') }
  };
}

/**
 * lines: [{item, qty, needBy(Date), supplier, cur, price, priceMode, material, desc, product, shipFrom, leadtime,
 *          uom, shelfLife, taxCode, remark, needs?: [{needBy, qty}], supplierName, site}]
 * curs: KRW 제외 통화 목록(등장 순), rates: {USD: 1339.3}, base: 작성일(Date)
 * schedule: 구매일정 막대 [{start, len}] × 5 (반 달 단위, len 0 = 빈 줄, 없으면 예시)
 * extra: {title: 구매내역서 제목(사업부 담당 확인 B2), confirmer: '홍길동 과장'(A2)}
 */
function buildPurchasePlan_(lines, curs, rates, base, schedule, extra) {
  extra = extra || {};
  var ops = [];
  var S = TPL.SUMMARY, D = TPL.DETAIL;
  var add = function (o) { ops.push(o); };
  var set = function (s, r, c, v) { add({ op: 'set', s: s, r: r, c: c, v: v }); };
  var nf = function (s, r, c, f) { add({ op: 'nf', s: s, r: r, c: c, f: f }); };
  var hasKRW = lines.some(function (l) { return l.cur === 'KRW'; });

  /* ---------- 구매세부내역 ---------- */
  // 템플릿의 예시 모양(머리글·합계 칸)을 먼저 지우고 통화 수·품목 수에 맞게 다시 그림 (열 너비는 템플릿 그대로)
  add({ op: 'clear', s: D, r1: 1, c1: 1, r2: 30, c2: TPL.D_LAST });
  // 1~2행: 작성일, 통화별 환율 (O1 날짜, P1.. 통화, P2.. 환율)
  add({ op: 'fmt', s: D, r: 1, from: TPL.P_D_DATE, c1: 2, c2: TPL.D_LAST });
  add({ op: 'fmt', s: D, r: 2, from: TPL.P_D_RATE, c1: 2, c2: TPL.D_LAST });
  set(D, 1, 15, { date: fmtDate_(base) });
  var rateCell = {};
  curs.forEach(function (c, i) {
    add({ op: 'cellFmt', s: D, r: 1, c: 16 + i, fs: TPL.PROTO, fr: TPL.P_D_DATE, fc: 16 });
    add({ op: 'cellFmt', s: D, r: 2, c: 16 + i, fs: TPL.PROTO, fr: TPL.P_D_RATE, fc: 16 });
    set(D, 1, 16 + i, c);
    set(D, 2, 16 + i, Number(rates[c]));
    rateCell[c] = '$' + colA_(16 + i) + '$2';
  });

  // 쓴 통화만: 외화 TTL 줄 + (원화 품목이 있을 때만) TTL(KRW) + Total
  var head = 5 + curs.length + (hasKRW ? 1 : 0), first = head + 1, last = head + lines.length;
  var I = '$I$' + first + ':$I$' + last, K = '$K$' + first + ':$K$' + last;
  var r = 3, parts = [];
  curs.forEach(function (c) {
    add({ op: 'fmt', s: D, r: r, from: TPL.P_D_TTL, c1: 2, c2: TPL.D_LAST });
    set(D, r, 10, 'TTL(' + c + ')');
    set(D, r, 11, '=SUMIF(' + I + ',"' + c + '",' + K + ')');
    nf(D, r, 11, curFmt_(c));
    parts.push('K' + r + '*' + rateCell[c]);
    r++;
  });
  if (hasKRW) {
    add({ op: 'fmt', s: D, r: r, from: TPL.P_D_TTLKRW, c1: 2, c2: TPL.D_LAST });
    set(D, r, 10, 'TTL(KRW)');
    set(D, r, 11, '=SUMIF(' + I + ',"KRW",' + K + ')');
    parts.push('K' + r);
    r++;
  }
  var note = rateNote_(curs, rates, base);
  add({ op: 'fmt', s: D, r: r, from: TPL.P_D_TOTAL, c1: 2, c2: TPL.D_LAST });
  set(D, r, 10, 'Total');
  set(D, r, 11, '=' + parts.join('+'));
  set(D, r, 12, note);
  var detailTotalRow = r;
  r++;
  add({ op: 'fmt', s: D, r: r, from: TPL.P_D_SPACER, c1: 2, c2: TPL.D_LAST });
  add({ op: 'height', s: D, r: r, pt: 8.25 });

  add({ op: 'fmt', s: D, r: head, from: TPL.P_D_HEAD, c1: 2, c2: TPL.D_LAST });
  add({ op: 'height', s: D, r: head, pt: 39.75 });
  ['L/I', 'Program', 'Item No.', 'Material', 'Description', 'Product\n Name', 'Qty', 'CUR', 'Unit Price', 'Amount',
    'Ship From', 'Leadtime', 'UoM', 'Shelf Life', 'Supplier', 'Tax\nCode', 'Price \n Mode', '비고', 'Need-by\nDate', '수량', 'SUPPLIER', 'SITE']
    .forEach(function (h, i) { set(D, head, 2 + i, h); });

  lines.forEach(function (l, i) {
    var n = first + i;
    add({ op: 'fmt', s: D, r: n, from: TPL.P_D_DATA, c1: 2, c2: TPL.D_LAST });
    var needs = l.needs || [{ needBy: l.needBy, qty: l.qty }], multi = needs.length > 1;
    add({ op: 'height', s: D, r: n, pt: 15 * (multi ? needs.length : 1) });
    // T Need-by · U 수량: 여러 건이면 줄마다 (같은 줄끼리 짝)
    var row = [i + 1, txt_(l.program || ''), txt_(l.item), txt_(l.material), txt_(l.desc), txt_(l.product), l.qty, l.cur, l.price, '=J' + n + '*H' + n,
      txt_(l.shipFrom), txt_(l.leadtime), txt_(l.uom), txt_(l.shelfLife), txt_(l.supplier), l.taxCode, l.priceMode, txt_(remarkWithDeadline_(l)),
      multi ? needDates_(needs) : (l.needBy ? { date: fmtDate_(toDate_(l.needBy)) } : ''), multi ? needQtys_(needs) : l.qty, txt_(l.supplierName || ''), txt_(l.site || '')];
    row.forEach(function (v, j) { if (v !== '' && v !== null && v !== undefined) set(D, n, 2 + j, v); });
    nf(D, n, 10, curFmt_(l.cur));
    nf(D, n, 11, curFmt_(l.cur));
    nf(D, n, 20, 'yyyy-mm-dd');
    if (multi) { add({ op: 'wrap', s: D, r: n, c: 20 }); add({ op: 'wrap', s: D, r: n, c: 21 }); }
    var moqN = toNumber_(l.moq);   // 수량이 MOQ 보다 적으면 주황
    if (moqN !== null && moqN > 0 && Number(l.qty) < moqN) add({ op: 'bg', s: D, r: n, c: 21, color: TPL.MOQ_FILL });
    if (/\n/.test(row[17])) add({ op: 'wrap', s: D, r: n, c: 19 });   // 비고 + 발주 마감 두 줄
    // 담당자 입력 칸
    if (!l.program) add({ op: 'bg', s: D, r: n, c: 3, color: TPL.FILL });
    if (!l.shipFrom) add({ op: 'bg', s: D, r: n, c: 12, color: TPL.FILL });
    if (!l.leadtime) add({ op: 'bg', s: D, r: n, c: 13, color: TPL.FILL });
  });
  add({ op: 'bottom', s: D, r: last, c1: 2, c2: TPL.D_LAST });
  add({ op: 'list', s: D, r1: first, r2: last, c: 12, items: ['Air', 'Ocean'] });
  add({ op: 'freeze', s: D, rows: head, cols: 4 });

  /* ---------- 구매요약 ---------- */
  var groups = summarize_(lines);
  set(S, 3, 8, curs.length + (hasKRW ? 1 : 0) === 1 ? '구매금액(' + (curs[0] || 'KRW') + ')' : '구매금액');
  var DP = "'" + D + "'!";
  var P = DP + '$P$' + first + ':$P$' + last, IC = DP + I, H = DP + '$H$' + first + ':$H$' + last, KC = DP + K;
  r = 4;
  groups.forEach(function (g, i) {
    add({ op: 'fmt', s: S, r: r, from: TPL.P_S_VENDOR, c1: 2, c2: 12 });
    add({ op: 'height', s: S, r: r, pt: 24.75 });
    var crit = P + ',$L' + r + ',' + IC + ',$G' + r;
    set(S, r, 2, i + 1);
    set(S, r, 3, g.supplier);
    set(S, r, 4, g.mainMaterial);
    set(S, r, 5, '=COUNTIFS(' + crit + ')');
    set(S, r, 6, '=SUMIFS(' + H + ',' + crit + ')');
    set(S, r, 7, g.cur);
    set(S, r, 8, '=SUMIFS(' + KC + ',' + crit + ')');
    nf(S, r, 8, curFmt_(g.cur));
    set(S, r, 9, isSpotMode_(g.priceMode) ? 'Sole source' : g.priceMode);   // Spot 단가(DB) = 단독 공급
    set(S, r, 12, g.supplier);   // 수식용 도우미(회색 글자). C열은 "PPG(제작사, US)"처럼 자유롭게 고쳐도 됨
    r++;
  });
  var gEnd = r - 1, krw = [];
  var allCurs = curs.concat(hasKRW ? ['KRW'] : []);
  allCurs.forEach(function (c) {
    var rng = function (col) { return '$' + col + '$4:$' + col + '$' + gEnd; };
    add({ op: 'fmt', s: S, r: r, from: TPL.P_S_CUR, c1: 2, c2: 12 });
    add({ op: 'height', s: S, r: r, pt: 24.75 });
    add({ op: 'merge', s: S, r1: r, c1: 2, r2: r, c2: 4 });
    add({ op: 'merge', s: S, r1: r, c1: 8, r2: r, c2: 9 });
    set(S, r, 2, 'CUR 별 합계');
    set(S, r, 5, '=SUMIF(' + rng('G') + ',G' + r + ',' + rng('E') + ')');
    set(S, r, 6, '=SUMIF(' + rng('G') + ',G' + r + ',' + rng('F') + ')');
    set(S, r, 7, c);
    set(S, r, 8, '=SUMIF(' + rng('G') + ',G' + r + ',' + rng('H') + ')');
    nf(S, r, 8, curFmt_(c));
    krw.push(c === 'KRW' ? 'H' + r : 'H' + r + '*' + DP + rateCell[c]);
    r++;
  });
  add({ op: 'fmt', s: S, r: r, from: TPL.P_S_TOTAL, c1: 2, c2: 12 });
  add({ op: 'height', s: S, r: r, pt: 24.75 });
  add({ op: 'merge', s: S, r1: r, c1: 2, r2: r, c2: 7 });
  add({ op: 'merge', s: S, r1: r, c1: 8, r2: r, c2: 9 });
  set(S, r, 2, '총 합계 (KRW 표기)');
  set(S, r, 8, '=' + krw.join('+'));
  r++;
  add({ op: 'fmt', s: S, r: r, from: TPL.P_S_NOTE, c1: 2, c2: 12 });
  add({ op: 'merge', s: S, r1: r, c1: 6, r2: r, c2: 9 });
  set(S, r, 6, '=' + DP + 'L' + detailTotalRow);

  return ops.concat(scheduleConfirmOps_(base, schedule, extra));
}

/** 구매일정·사업부 담당 확인 탭 (계약·Spot 구매내역서 공통) */
/** 구매일정 탭 위치: 기본(계약 · Spot 템플릿) = 4행 연도 · 5행 월 · 6~10행 막대, D열 L/T, E열부터 일정, W·X 칸이 서식 원본 */
var SCHED_LAYOUT = { yr: 4, mr: 5, r0: 6, lt: 4, c0: 5, fa: 23, fb: 24, minCols: 28 };
function scheduleConfirmOps_(base, schedule, extra, layout) {
  extra = extra || {};
  var L = layout || {}, LY = {};
  Object.keys(SCHED_LAYOUT).forEach(function (k) { LY[k] = L[k] !== undefined ? L[k] : SCHED_LAYOUT[k]; });
  var ops = [];
  var add = function (o) { ops.push(o); };
  var set = function (s, r, c, v) { add({ op: 'set', s: s, r: r, c: c, v: v }); };
  /* ---------- 구매일정: 작성일 달부터 표시 개월(기본 12) 머리글 (E열부터 달마다 P칸: 반 달 2칸 · 0.25개월 4칸)
     분기 보기: 작성일이 든 분기부터 표시 연수 × 4 분기, 분기마다 3칸(한 칸 = 한 달) ---------- */
  var G = L.sheet || TPL.SCHEDULE, geo = schedGeom_(schedule, base), P = geo.P, slots = geo.slots, C0 = LY.c0;
  var lastCol = C0 - 1 + slots, clearTo = Math.max(LY.minCols, lastCol), YR = LY.yr, MR = LY.mr;
  add({ op: 'ensureCols', s: G, n: clearTo });   // 표시 개월·칸이 늘어 탭 열이 모자라면 늘림
  // 일정 칸 너비를 모두 같게 (템플릿에 따라 Y·AA·AB가 넓게 남는 경우가 있음). 0.25개월 칸은 반 너비 → 한 달 너비는 같음 · 분기 보기 달 칸은 조금 넓게
  var colPx = geo.q ? SCHEDULE_COL_PX + 7 : P === 4 ? Math.round(SCHEDULE_COL_PX / 2) : SCHEDULE_COL_PX;
  for (var wc = C0; wc <= lastCol; wc++) add({ op: 'width', s: G, c: wc, px: colPx });
  // 연도·월 병합을 먼저 모두 풀어야 서식 복사가 병합 칸과 겹치지 않음
  // (구글 시트: "부분적으로 병합과 교차되는 붙여넣기를 실행할 수 없습니다")
  add({ op: 'unmerge', s: G, r1: YR, c1: C0, r2: MR, c2: clearTo });
  // 반 달(기본 템플릿): 11번째 달(Y)부터는 템플릿에 서식이 없을 수 있어 W·X 서식을 복사 (표시 개월이 늘면 그만큼)
  // 그 밖(0.25개월 · 분기 보기 · 다른 템플릿): 모든 칸을 다시 — 묶음(달 · 분기) 첫 칸은 fa(왼쪽 실선), 나머지는 fb(왼쪽 점선·오른쪽 실선)를
  // 왼쪽부터 차례로 덮어 묶음 경계는 실선, 안쪽 경계는 점선. 서식 원본 칸(fa)은 맨 나중에 (먼저 덮으면 뒤 칸이 바뀐 서식을 복사함)
  var allFmt = geo.q || P === 4 || L.allFmt;
  var fmtCol = function (fr, qc) { add({ op: 'cellFmt', s: G, r: fr, c: qc, fs: G, fr: fr, fc: (qc - C0) % P === 0 ? LY.fa : LY.fb }); };
  for (var fr = YR; fr <= LY.r0 + SCHEDULE_TASKS.length - 1; fr++) {
    if (!allFmt) {
      for (var fc = LY.fa + 2; fc < lastCol; fc += 2) {
        add({ op: 'cellFmt', s: G, r: fr, c: fc, fs: G, fr: fr, fc: LY.fa });
        add({ op: 'cellFmt', s: G, r: fr, c: fc + 1, fs: G, fr: fr, fc: LY.fb });
      }
    } else if (fr === YR) {   // 연도 줄은 첫 칸(E) 서식으로 (W·X 의 연도 줄은 병합 안쪽이라 서식이 없음)
      for (var yc = C0 + 1; yc <= lastCol; yc++) add({ op: 'cellFmt', s: G, r: fr, c: yc, fs: G, fr: fr, fc: C0 });
    } else {
      for (var qc = C0; qc <= lastCol; qc++) if (qc !== LY.fa) fmtCol(fr, qc);
      if (LY.fa <= lastCol) fmtCol(fr, LY.fa);
    }
  }
  for (var mc = C0; mc <= lastCol; mc += P) add({ op: 'merge', s: G, r1: MR, c1: mc, r2: MR, c2: mc + P - 1 });   // 월(분기) 칸: P칸씩
  for (var c = C0; c <= clearTo; c++) set(G, YR, c, '');
  var st = geo.start || new Date(base.getFullYear(), base.getMonth(), 1);
  var y = st.getFullYear(), m = st.getMonth() + 1, segStart = C0;
  for (var k = 0; k < geo.groups; k++) {
    var col = C0 + k * P, qn = Math.floor((m - 1) / 3) + 1;
    set(G, MR, col, geo.q ? qn + 'Q' : m);
    var endOfYear = (geo.q ? qn === 4 : m === 12) || k === geo.groups - 1;
    if (endOfYear) {
      add({ op: 'cellFmt', s: G, r: YR, c: segStart, fs: G, fr: YR, fc: C0 });
      set(G, YR, segStart, y + '년');
      add({ op: 'merge', s: G, r1: YR, c1: segStart, r2: YR, c2: col + P - 1 });
      segStart = col + P;
    }
    m += geo.q ? 3 : 1;
    if (m > 12) { m -= 12; y++; }
  }

  // 막대: 일정 줄(기본 6~10행), 일정 첫 열부터 표시 칸 수만큼. L/T(D열)는 막대 길이로 계산
  normSchedule_(schedule, slots).forEach(function (b, i) {
    var row = LY.r0 + i;
    set(G, row, LY.lt, b.len ? schedLen_(b.len, geo.unit) : b.none ? '-' : '');
    for (var k = 0; k < slots; k++) {
      add({ op: 'bg', s: G, r: row, c: C0 + k, color: k >= b.start && k < b.start + b.len ? SCHEDULE_COLORS[i] : '#ffffff' });
    }
  });

  /* ---------- 사업부 담당 확인 ---------- */
  // A2 사업부 담당자(이름 직급), B2 제목 = 구매내역서 제목, C2 확인 날짜는 담당자가 직접 입력(노란 칸)
  var CF = L.confirm || TPL.CONFIRM, who = normPerson_(extra.confirmer);
  if (who) set(CF, 2, 1, who);
  else add({ op: 'bg', s: CF, r: 2, c: 1, color: TPL.FILL });
  set(CF, 1, 2, L.confirmHead || '구매내역서 제목');
  set(CF, 2, 2, txt_(extra.title || ''));
  add({ op: 'bg', s: CF, r: 2, c: 3, color: TPL.FILL });

  return ops;
}

/* ------------------------------------------------------------------
 * 견적요청서 (RFQ)
 * 템플릿: templates/견적요청서_템플릿.xlsx 의 RFQ_List 탭
 *   B L/I · C KE Item No · D Item name · E Description · F QPL(Mfg) · G UOM · H Remark
 *   I~T 월별 수량(작성일 달부터 12개월) · U RFQ Qty(ttl) · V~AE 업체 기입란
 * ------------------------------------------------------------------ */
var RFQ = {
  SHEET: 'RFQ_List', FIRST: 3, MONTHS: 12,
  C: { LI: 2, KE: 3, NAME: 4, DESC: 5, QPL: 6, UOM: 7, REMARK: 8, M0: 9, TOTAL: 21, LAST: 31 },
  REMARK: 'MFG COC/TR', SUFFIX: 'Material Spot', ROW_PT: 26.25,
  MONTH_PX: 64, TOTAL_PX: 80,  // 월 칸·RFQ Qty 칸 너비 (큰 수량도 ### 없이)
  REMARK_PX: 110               // H열 Remark (MFG COC/TR 이 잘리지 않게)
};

/** Need-by 가 작성일 달부터 몇 번째 달 칸인지 (0~11). 범위를 벗어나면 맨 앞/뒤 칸과 함께 표시 */
function rfqMonth_(base, needBy) {   // base: 첫 달 (rfqStart_)
  if (!needBy) return { k: 0, note: 'Need-by 없음 → 첫 달 칸' };
  var k = (needBy.getFullYear() - base.getFullYear()) * 12 + needBy.getMonth() - base.getMonth();
  if (k < 0) return { k: 0, note: 'Need-by가 첫 달보다 이전 → 첫 달 칸' };
  if (k >= RFQ.MONTHS) return { k: RFQ.MONTHS - 1, note: 'Need-by가 가장 이른 Need-by 보다 12개월 넘게 뒤 → 마지막 달 칸' };
  return { k: k, note: '' };
}

/** 품목의 Need-by 별 수량 [{qty, needBy(Date|null)}]. parts 가 없으면(예전 기록) 품목 하나 = 한 건 */
function rfqParts_(it) {
  var ps = it.parts && it.parts.length ? it.parts : [{ qty: it.qty, needBy: it.needBy }];
  return ps.map(function (p) { return { qty: Number(toNumber_(p.qty)) || 0, needBy: toDate_(p.needBy) }; });
}

/**
 * 견적요청서·견적종합 월 칸의 첫 달: 가장 이른 Need-by 의 달 (12개월).
 * Need-by 가 하나도 없으면 작성일 달
 */
function rfqStart_(items, base) {
  var first = null;
  items.forEach(function (it) { rfqParts_(it).forEach(function (p) { if (p.needBy && (!first || p.needBy < first)) first = p.needBy; }); });
  var d = first || base;
  return new Date(d.getFullYear(), d.getMonth(), 1);
}

/** 월 칸(0~11) → 그 달 수량 합계. 같은 달 Need-by 가 여러 건이면 더함 */
function rfqMonthQty_(base, it) {
  var m = {};
  rfqParts_(it).forEach(function (p) { var k = rfqMonth_(base, p.needBy).k; m[k] = (m[k] || 0) + p.qty; });
  return m;
}

/**
 * 같은 자재(Item)는 Need-by 가 달라도 한 줄로 합친다.
 * 이름·Description 등은 처음 줄 값, qty 는 합계, needBy 는 가장 이른 날, parts 에 Need-by 별 수량 (날짜순)
 */
function mergeRfqItems_(items) {
  var out = [], at = {};
  items.forEach(function (it) {
    var key = String(it.item || '').trim().toUpperCase(), parts = (it.parts && it.parts.length ? it.parts : [{ qty: it.qty, needBy: it.needBy, program: it.program }]);
    var g = key ? out[at[key]] : null;
    if (!g) {
      g = {};
      Object.keys(it).forEach(function (k) { g[k] = it[k]; });
      g.parts = [];
      if (key) at[key] = out.length;
      out.push(g);
    }
    parts.forEach(function (p) { g.parts.push({ qty: p.qty, needBy: p.needBy || '', program: p.program || '' }); });
  });
  out.forEach(function (g) {
    g.parts.sort(function (a, b) { var x = toDate_(a.needBy), y = toDate_(b.needBy); return (x ? +x : Infinity) - (y ? +y : Infinity); });
    g.qty = g.parts.reduce(function (t, p) { return t + (Number(toNumber_(p.qty)) || 0); }, 0);
    g.needBy = g.parts[0].needBy;
    g.program = uniq_(g.parts.map(function (p) { return String(p.program || '').trim(); }).filter(String)).join(', ');
  });
  return out;
}

/* ------------------------------------------------------------------
 * 로그인: 담당자 이메일을 입력해 로그인, 4시간이 지나면 다시 로그인
 * ------------------------------------------------------------------ */
var SESSION_HOURS = 4;
function normEmail_(s) { return String(s == null ? '' : s).trim().toLowerCase(); }
function isEmail_(s) { return /^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(normEmail_(s)); }
/** 로그인 시각(ms)으로 아직 유효한지 */
function sessionValid_(loginAt, now) {
  loginAt = Number(loginAt) || 0;
  return loginAt > 0 && now >= loginAt - 60000 && now - loginAt < SESSION_HOURS * 3600000;
}

/** 'yyyy-mm-dd' 또는 Date → 'm/d' */
function dueText_(d) {
  d = toDate_(d);
  return d ? (d.getMonth() + 1) + '/' + d.getDate() : '';
}

/**
 * 견적요청서 제목. 예: [KE] RFQ // 261110 Boeing Chemical Material Spot (due 11/20)
 * biz(사업)·kind(자재특성)는 비우면 빠진다. suffix 기본 'Material Spot'
 */
function rfqTitle_(base, biz, kind, suffix, due) {
  var ymd = fmtDate_(base).replace(/-/g, '').slice(2);
  var mid = [biz, kind, suffix === undefined ? RFQ.SUFFIX : suffix]
    .map(function (x) { return String(x || '').replace(/\s+/g, ' ').trim(); }).filter(String).join(' ');
  var d = dueText_(due);
  return '[KE] RFQ // ' + ymd + (mid ? ' ' + mid : '') + (d ? ' (due ' + d + ')' : '');
}

/**
 * 견적요청서 작성 계획 (applyPlan_ 과 같은 작업 목록).
 * items: [{item, registered, name, desc, qpl, uom, remark, qty, needBy(Date)}]
 */
function buildRfqPlan_(items, base) {
  var ops = [], S = RFQ.SHEET, C = RFQ.C;
  base = rfqStart_(items, base);   // 월 칸은 가장 이른 Need-by 달부터
  var set = function (r, c, v) { ops.push({ op: 'set', s: S, r: r, c: c, v: v }); };
  for (var w = 0; w < RFQ.MONTHS; w++) ops.push({ op: 'width', s: S, c: C.M0 + w, px: RFQ.MONTH_PX });
  ops.push({ op: 'width', s: S, c: C.TOTAL, px: RFQ.TOTAL_PX });
  ops.push({ op: 'width', s: S, c: C.REMARK, px: RFQ.REMARK_PX });
  for (var k = 0; k < RFQ.MONTHS; k++) {
    var d = new Date(base.getFullYear(), base.getMonth() + k, 1);
    set(2, C.M0 + k, { date: fmtDate_(d) });
  }
  items.forEach(function (it, i) {
    var r = RFQ.FIRST + i;
    if (i) ops.push({ op: 'rowFmt', s: S, fs: S, fr: RFQ.FIRST, r: r, c1: 1, c2: C.LAST });
    ops.push({ op: 'height', s: S, r: r, pt: RFQ.ROW_PT });
    set(r, C.LI, i + 1);
    set(r, C.KE, keNo_(it));
    set(r, C.NAME, txt_(it.name || ''));
    set(r, C.DESC, txt_(it.desc || ''));
    set(r, C.QPL, txt_(it.qpl || ''));
    set(r, C.UOM, txt_(it.uom || ''));
    set(r, C.REMARK, txt_(it.remark === undefined ? RFQ.REMARK : it.remark));
    var mq = rfqMonthQty_(base, it);
    for (var m = 0; m < RFQ.MONTHS; m++) set(r, C.M0 + m, mq[m] ? mq[m] : '');
    set(r, C.TOTAL, '=SUM(' + colA_(C.M0) + r + ':' + colA_(C.M0 + RFQ.MONTHS - 1) + r + ')');
  });
  return ops;
}

/**
 * 메일 본문 (HTML + 글자). items 는 견적요청서와 같은 목록, due 'm/d', signature HTML
 * remind: {sentOn: 'm/d'} 이면 재요청(아직 견적을 못 받은 업체에 다시) 문구
 */
/** 견적요청서 · 메일의 KE No: 자재정보에 없는 자재(registered false)나 빈 코드는 TBD */
function keNo_(it) { return !it || it.registered === false || !String(it.item || '').trim() ? 'TBD' : String(it.item).trim(); }

/**
 * 견적요청서 수정 내역 (메일 · 기록용): 예전 품목 → 새 품목, 같은 Item 끼리 비교
 *   [{item, name, kind: 'added'|'removed'|'changed', before, after}] (before/after = '수량 · Need-by')
 */
function rfqChanges_(oldRows, newRows) {
  var sum = function (rows, key) {
    var ps = [];
    (rows || []).forEach(function (r) { if (rfqRowKey_(r) === key) rfqParts_(r).forEach(function (p) { ps.push(p); }); });
    if (!ps.length) return null;
    var tot = ps.reduce(function (t, p) { return t + (Number(toNumber_(p.qty)) || 0); }, 0);
    return { qty: tot, text: qtyText_(tot) + ' · ' + ps.map(function (p) { var d = toDate_(p.needBy); return (d ? fmtDate_(d) : 'ASAP') + (ps.length > 1 ? ' (' + qtyText_(p.qty) + ')' : ''); }).join(', ') };
  };
  var keys = uniq_((oldRows || []).map(rfqRowKey_).concat((newRows || []).map(rfqRowKey_))), out = [];
  keys.forEach(function (k) {
    var a = sum(oldRows, k), b = sum(newRows, k), row = (newRows || []).concat(oldRows || []).filter(function (r) { return rfqRowKey_(r) === k; })[0] || {};
    var base = { item: keNo_(row) === 'TBD' ? (row.name || row.item || '') : row.item, name: row.name || '' };
    if (!a && b) out.push(Object.assign(base, { kind: 'added', before: '', after: b.text }));
    else if (a && !b) out.push(Object.assign(base, { kind: 'removed', before: a.text, after: '' }));
    else if (a && b && a.text !== b.text) out.push(Object.assign(base, { kind: 'changed', before: a.text, after: b.text }));
  });
  return out;
}

function rfqEmail_(items, due, signatureHtml, remind) {
  var e = function (s) { return String(s == null ? '' : s).replace(/[&<>"]/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]; }); };
  var qty = function (n) { return Number(n).toLocaleString('en-US', { maximumFractionDigits: 4 }); };
  var need = function (d) { d = toDate_(d); return d ? fmtDate_(d) : 'ASAP'; };
  // Need-by 가 여러 건이면 날짜마다 (수량)
  var needs = function (it, sep) {
    var ps = rfqParts_(it);
    return ps.length < 2 ? need(ps[0].needBy) : ps.map(function (p) { return need(p.needBy) + ' (' + qty(p.qty) + ')'; }).join(sep);
  };
  var cell = 'border:1px solid #000;padding:4px 6px;font-family:Arial,sans-serif;font-size:10pt;';
  var head = ['L/I', 'KE No', 'Product Name', 'Description', 'QPL<br>(Mfg)', 'UOM', 'Remark', 'Qty', 'Need-By'];
  var keNo = keNo_;   // 견적요청서 파일과 같은 규칙 (미등록은 TBD)
  var table = '<table style="border-collapse:collapse;margin:8px 0 16px">' +
    '<tr>' + head.map(function (h, i) {
      return '<th style="' + cell + 'background:#deeaf6;font-weight:bold;text-align:' + (i === 2 ? 'left' : 'center') + ';white-space:nowrap">' + h + '</th>';
    }).join('') + '</tr>' +
    items.map(function (it, i) {
      var v = [i + 1, e(keNo(it)), e(it.name), e(it.desc), e(it.qpl), e(it.uom), e(it.remark === undefined ? RFQ.REMARK : it.remark), qty(it.qty), needs(it, '<br>')];
      return '<tr>' + v.map(function (x, j) { return '<td style="' + cell + 'text-align:' + (j === 2 ? 'left' : 'center') + (j === 1 || j === 8 ? ';white-space:nowrap' : '') + '">' + x + '</td>'; }).join('') + '</tr>';
    }).join('') + '</table>';
  var p = function (t) { return '<p style="margin:0 0 14px;font-family:Arial,sans-serif;font-size:10pt">' + t + '</p>'; };
  var dueLine = 'We would like to have a quote on the items as you can find in the below' + (due ? ' due ' + e(due) : ' ASAP') + '.';
  if (remind && remind.revised) dueLine = 'Please note that our RFQ has been revised (items or quantities have changed' + (remind.changes && remind.changes.length ? ' as shown below' : '') + '). ' + dueLine;
  else if (remind) dueLine = 'This is a kind reminder of our RFQ' + (remind.sentOn ? ' sent on ' + e(remind.sentOn) : '') + '. We have not received your quotation yet, ' +
    'and we would appreciate it if you could send it' + (due ? ' by ' + e(due) : ' as soon as possible') + '. ' +
    (remind.branch ? 'The items listed below are still open — please quote only these items (the other items in the attached RFQ have been closed).'
      : 'If you have already quoted some of the items, please send your quotation for the remaining items.');
  // 수정 메일: 바뀐 내용 표 (추가 · 삭제 · 수량/Need-by 변경)
  var KIND = { added: 'Added', removed: 'Removed', changed: 'Changed' };
  var ch = remind && remind.revised ? (remind.changes || []) : [];
  var chTable = !ch.length ? '' : '<table style="border-collapse:collapse;margin:8px 0 16px">' +
    '<tr>' + ['KE No / Item', 'Product Name', 'Change', 'Before (Qty · Need-By)', 'After (Qty · Need-By)'].map(function (h) { return '<th style="' + cell + 'background:#fff2cc;font-weight:bold;text-align:center;white-space:nowrap">' + h + '</th>'; }).join('') + '</tr>' +
    ch.map(function (c) {
      return '<tr>' + [e(c.item), e(c.name), '<b>' + KIND[c.kind] + '</b>', e(c.before || '-'), e(c.after || '-')].map(function (x, j) { return '<td style="' + cell + 'text-align:' + (j === 1 ? 'left' : 'center') + '">' + x + '</td>'; }).join('') + '</tr>';
    }).join('') + '</table>';
  var html = '<div>' + p('Dear Sir/Madam,') + p('Hope you are doing well.') + p(dueLine) +
    (chTable ? p('Changes in this revision') + chTable : '') +
    p('Please review and let us know the relevant information attached.') + p('Below is the summary of the RFQ') +
    table + p('Thank you') + (signatureHtml ? '<div>' + signatureHtml + '</div>' : '') + '</div>';
  var text = ['Dear Sir/Madam,', '', 'Hope you are doing well.', '', dueLine.replace(/&amp;/g, '&'), '']
    .concat(ch.length ? ['Changes in this revision'].concat(ch.map(function (c) { return '- ' + KIND[c.kind] + ': ' + [c.item, c.name].filter(Boolean).join(' ') + (c.before ? ' | before ' + c.before : '') + (c.after ? ' | after ' + c.after : ''); }), ['']) : [])
    .concat(['Please review and let us know the relevant information attached.', '', 'Below is the summary of the RFQ', ''])
    .concat(items.map(function (it, i) { return (i + 1) + '. ' + [keNo(it), it.name, it.desc, it.qpl, it.uom, it.remark === undefined ? RFQ.REMARK : it.remark, qty(it.qty), needs(it, ', ')].join(' | '); }))
    .concat(['', 'Thank you']).join('\n');
  return { html: html, text: text };
}

/* ------------------------------------------------------------------
 * 견적요청서 수정 (메일을 보낸 뒤에도 품목 추가·제거·수량·Need-by 변경)
 * ------------------------------------------------------------------ */
/** 기록의 품목(합친 줄 또는 목록형 줄) → 화면에서 고치는 한 줄 = Need-by 한 건 */
function rfqLines_(items) {
  var out = [];
  (items || []).forEach(function (it) {
    var base = {};
    ['item', 'name', 'desc', 'qpl', 'uom', 'remark', 'material', 'registered'].forEach(function (k) { if (it[k] !== undefined) base[k] = it[k]; });
    var ps = it.parts && it.parts.length ? it.parts : [{ qty: it.qty, needBy: it.needBy, program: it.program }];
    ps.forEach(function (p) {
      var o = {};
      Object.keys(base).forEach(function (k) { o[k] = base[k]; });
      o.qty = p.qty; o.needBy = p.needBy ? fmtDate_(toDate_(p.needBy)) || String(p.needBy) : ''; o.program = p.program || '';
      out.push(o);
    });
  });
  return out;
}
/**
 * 견적 줄 목록 → [{x, at, part}] (at = 기록 품목 번호, part = Need-by 별로 나눈 줄의 번호 · 안 나눴으면 undefined)
 *   예전 기록(at 없음)은 품목과 같은 순서
 */
function quoteLines_(quoteItems) {
  return (quoteItems || []).map(function (x, j) { return { x: x || {}, at: x && x.at !== undefined && x.at !== null ? Number(x.at) : j, part: x && x.part !== undefined && x.part !== null ? Number(x.part) : undefined }; });
}
/** 견적요청서 양식: 기록에 없으면 제목으로 (양식 2 는 RFQ_YYMMDD_…) */
function rfqTemplateOf_(rec) { return rec.template || (/^RFQ_\d{6}/.test(String(rec.title || '')) ? 'list' : 'month'); }
function rfqRowKey_(it) { return itemKey_(it.item) || itemKey_(it.name); }
/**
 * 고친 품목에 맞춰 입력한 견적을 옮김 (같은 Item 끼리, 목록형은 Need-by 까지 같으면 우선)
 *   → {quoteItems: 새 품목 순서의 견적, added: [Item], removed: [Item]}
 */
function remapRfqQuote_(oldRows, oldQuoteItems, newRows) {
  var used = {}, q = oldQuoteItems || [];
  var find = function (row, exact) {
    for (var i = 0; i < oldRows.length; i++) {
      if (used[i] || rfqRowKey_(oldRows[i]) !== rfqRowKey_(row)) continue;
      if (exact && fmtDate_(toDate_(oldRows[i].needBy)) !== fmtDate_(toDate_(row.needBy))) continue;
      return i;
    }
    return -1;
  };
  var idx = newRows.map(function (r) { var i = find(r, true); if (i >= 0) used[i] = 1; return i; });
  idx = idx.map(function (i, k) { if (i >= 0) return i; var j = find(newRows[k], false); if (j >= 0) used[j] = 1; return j; });
  var oldKeys = uniq_(oldRows.map(rfqRowKey_)), newKeys = uniq_(newRows.map(rfqRowKey_));
  var lines = quoteLines_(q), out = [];
  var partsOf = function (r) { return r && r.parts && r.parts.length > 1 ? r.parts.length : 0; };
  idx.forEach(function (i, k) {   // 새 품목 k ← 예전 품목 i 의 견적 줄(나눈 줄 포함)
    var mine = i >= 0 ? lines.filter(function (l) { return l.at === i && !(l.x.sk > 0); }) : [];   // 업체별 수량 나눔은 첫 줄만 (수정하면 다시 나눔)
    var split = mine.some(function (l) { return l.part !== undefined; });
    if (split && partsOf(oldRows[i]) && partsOf(oldRows[i]) === partsOf(newRows[k])) {
      mine.forEach(function (l) { var o = {}; Object.keys(l.x).forEach(function (f) { if (f !== 'sk' && f !== 'sq') o[f] = l.x[f]; }); o.at = k; o.part = l.part; out.push(o); });
    } else {
      var base = mine[0] ? mine[0].x : { quotes: {} }, o = {};   // Need-by 건수가 바뀌면 나눈 줄은 첫 줄로 합침
      Object.keys(base).forEach(function (f) { if (f !== 'part' && f !== 'sk' && f !== 'sq') o[f] = base[f]; });
      if (!o.quotes) o.quotes = {};
      o.at = k;
      out.push(o);
    }
  });
  return {
    quoteItems: out,
    added: newKeys.filter(function (k) { return oldKeys.indexOf(k) < 0; }),
    removed: oldKeys.filter(function (k) { return newKeys.indexOf(k) < 0; })
  };
}
/** 수정한 뒤 아직 메일을 안 보냈는지 (다음 메일은 [Revised]) */
function rfqRevisedPending_(rec) {
  if (!rec || rec.direct || !rec.rev || !rec.rev.at) return false;   // 견적 직접 입력은 메일이 없음
  var ms = rec.mails || [], last = ms[ms.length - 1];
  return !last || String(last.at || '') < String(rec.rev.at);
}
function revisedTitle_(title) { return '[Revised] ' + String(title || '').replace(/^\[(Revised|Reminder)\]\s*/i, ''); }

/* ------------------------------------------------------------------
 * 견적요청서 템플릿 2 (목록형): Need-by 마다 한 줄 (같은 자재여도 다음 줄)
 *   templates/견적요청서_템플릿2_목록형.xlsx · 1행 머리글, 2행부터 품목
 *   A L/I · B Part Number(Item name) · C Description · D Qty · E UOM · F U/P · G T/P · H Lead Time · I MOQ
 *   J MFG(QPL) · K Need by date · L Quality Doc(Remark) · M NOTE · N Program · O Supplier
 * ------------------------------------------------------------------ */
var RFQ2 = {
  SHEET: 'RFQ', FIRST: 2,
  C: { LI: 1, PN: 2, DESC: 3, QTY: 4, UOM: 5, UP: 6, TP: 7, LT: 8, MOQ: 9, QPL: 10, NEED: 11, DOC: 12, NOTE: 13, PROGRAM: 14, SUPPLIER: 15 },
  LAST: 15
};

/** 합친 품목(parts)을 Need-by 한 건마다 한 줄로 다시 나눔. 줄마다 그 건의 수량·Need-by·Program */
function splitRfqItems_(items) {
  var out = [];
  items.forEach(function (it) {
    var ps = it.parts && it.parts.length ? it.parts : [{ qty: it.qty, needBy: it.needBy, program: it.program }];
    ps.forEach(function (p) {
      var o = {};
      Object.keys(it).forEach(function (k) { if (k !== 'parts') o[k] = it[k]; });
      o.qty = Number(toNumber_(p.qty)) || 0;
      o.needBy = p.needBy || '';
      o.program = p.program !== undefined ? String(p.program || '') : String(it.program || '');
      out.push(o);
    });
  });
  return out;
}

/** 목록형 견적요청서 작성 계획. items 는 줄 단위 (splitRfqItems_) */
function buildRfq2Plan_(items) {
  var ops = [], S = RFQ2.SHEET, C = RFQ2.C;
  var set = function (r, c, v) { ops.push({ op: 'set', s: S, r: r, c: c, v: v }); };
  var dot = function (d) { d = toDate_(d); return d ? fmtDate_(d).replace(/-/g, '.') : 'ASAP'; };
  items.forEach(function (it, i) {
    var r = RFQ2.FIRST + i;
    if (i) ops.push({ op: 'rowFmt', s: S, fs: S, fr: RFQ2.FIRST, r: r, c1: 1, c2: RFQ2.LAST });
    set(r, C.LI, i + 1);
    set(r, C.PN, txt_(it.name || it.item || ''));
    set(r, C.DESC, txt_(it.desc || ''));
    set(r, C.QTY, Number(it.qty) || 0);
    set(r, C.UOM, it.uom || '');
    set(r, C.TP, '=IF(ISNUMBER(F' + r + '), D' + r + '*F' + r + ', "")');
    set(r, C.QPL, txt_(it.qpl || ''));
    set(r, C.NEED, dot(it.needBy));                 // 샘플처럼 2027.02.01 글자
    set(r, C.DOC, txt_(it.remark === undefined ? RFQ.REMARK : it.remark));
    set(r, C.PROGRAM, txt_(it.program || ''));
  });
  return ops;
}

/** 목록형 파일 이름: RFQ_261110_KE_HW_YWK_AH-64E_EFAB (빈 칸은 빠짐, 공백은 _) */
function rfq2FileName_(base, kind, initials, program) {
  var clean = function (x) { return String(x || '').trim().replace(/[\\/:*?"<>|]/g, '').replace(/\s+/g, '_'); };
  var ymd = fmtDate_(base).replace(/-/g, '').slice(2);
  return ['RFQ', ymd, 'KE', clean(kind), clean(initials).toUpperCase(), clean(program)].filter(String).join('_');
}

/* ------------------------------------------------------------------
 * 구매 이력: 소요제기를 완료할 때 실제 구매 줄을 구매이력 탭에 쌓음 (올릴지·뺄 줄을 고름)
 *   긴급으로 비싸게 산 건처럼 튀는 데이터는 빼고 올릴 수 있음
 * ------------------------------------------------------------------ */
var HISTORY = {
  SHEET: '구매이력',
  HEAD: ['등록일', '소요제기 일자', 'Item', 'Description', '업체', 'SUPPLIER', '단가', 'CUR', '수량', 'UOM', '금액', 'MFG', 'L/T', '구분', '선정 사유', 'Program', '담당자', '파일', '기록 ID']
};
/** 이력 한 줄 → 시트 값 (HEAD 순서) */
function historyRow_(h, who, today) {
  var price = toNumber_(h.price), qty = toNumber_(h.qty);
  return [today, h.reqDate || '', h.item || '', h.desc || '', h.supplier || '', h.supplierName || '', price === null ? (h.price || '') : price, String(h.cur || '').toUpperCase(),
    qty === null ? (h.qty || '') : qty, h.uom || '', price !== null && qty !== null ? Math.round(price * qty * 100) / 100 : '', h.mfg || '', h.lt || '', h.mode || '',
    h.reason || '', h.program || '', who || '', h.url || '', h.recId || ''].map(txt_);
}
/** 견적종합 값(5행부터)에서 선정(A열 TRUE)한 줄 → 이력 후보 */
function quoteSheetSelected_(values) {
  var out = [];
  (values || []).slice(SPOT.Q_FIRST - 1).forEach(function (r) {
    if (r[0] !== true && String(r[0]).toUpperCase() !== 'TRUE') return;
    if (!String(r[5] || '').trim()) return;
    var price = r[33];
    if (isNoBid_(price)) return;
    out.push({ item: itemKey_(r[5]), desc: String(r[6] || ''), supplier: String(r[29] || ''), qty: r[30], mfg: String(r[31] || ''), uom: String(r[32] || ''),
      price: price, cur: String(r[34] || ''), lt: String(r[37] || ''), reason: String(r[1] || ''), supplierName: String(r[SPOT.Q_SUP - 1] || '') });
  });
  return out;
}
/** HW 양식 견적 종합 값 → 선정한 줄 (A 체크). 3행부터, E P/N · F Part Name · G Qty · H UOM · I U/P · J L/T · L MFG · Q Supplier · R 검토 조건 · S CUR */
function hwQuoteSelected_(values) {
  var out = [];
  (values || []).slice(HW.Q_FIRST - 1).forEach(function (r) {
    var pn = String(r[4] || '').trim();
    if (!pn || (r[0] !== true && String(r[0]).toUpperCase() !== 'TRUE')) return;
    if (toNumber_(r[8]) === null) return;
    out.push({ item: itemKey_(pn), desc: String(r[5] || ''), supplier: String(r[16] || ''), qty: r[6], mfg: String(r[11] || ''), uom: String(r[7] || ''),
      price: r[8], cur: String(r[18] || 'USD'), lt: String(r[9] || ''), reason: String(r[17] || ''), supplierName: String(r[16] || '') });
  });
  return out;
}
/**
 * 이력 행들 → Item 별 가장 최근 구매 {year, qty, cur, price, supplier, date} (견적 종합의 '직전 구매' 채우기)
 * values: 구매이력 탭 값 (머리글 포함)
 */
function lastPurchases_(values, items) {
  var want = {}, out = {};
  (items || []).forEach(function (i) { want[itemKey_(i)] = 1; });
  (values || []).slice(1).forEach(function (r) {
    var k = itemKey_(r[2]);
    if (!want[k]) return;
    var d = toDate_(r[0]), cur = out[k];
    if (!cur || (d && (!cur._d || d >= cur._d))) out[k] = { _d: d, date: d ? fmtDate_(d) : '', year: d ? d.getFullYear() : '', qty: r[8], cur: String(r[7] || ''), price: r[6], supplier: String(r[4] || '') };
  });
  Object.keys(out).forEach(function (k) { delete out[k]._d; });
  return out;
}
/** 계약 만료 임박: 오늘부터 days 일 안에 계약종료가 끝나는 단가 (구분별) */
function expiringContracts_(contracts, today, days) {
  var end = new Date(today.getFullYear(), today.getMonth(), today.getDate() + (days || 90));
  return (contracts || []).filter(function (c) { return c.end && c.end >= today && c.end <= end && c.price !== null && c.price !== ''; })
    .sort(function (a, b) { return a.end - b.end; })
    .map(function (c) { return { item: c.item, supplier: c.supplier, mode: String(c.priceMode || '').toUpperCase(), price: c.price, cur: c.cur, end: fmtDate_(c.end), desc: c.desc || '', days: Math.round((c.end - today) / 86400000) }; });
}

/* ------------------------------------------------------------------
 * 견적 입력용 시트: 업체별 탭, 사이트 견적 입력 표와 같은 열 순서 (복사해 사이트에 붙여넣기)
 *   A No · B Item code · C Description(없으면 Item name) · D 요청 수량 · E Need-by | F U/P · G CUR · H Vendor Qty · I UOM · J MFG · K MOQ · L Lead Time · M Shelf Life · N Supplier Remarks
 * ------------------------------------------------------------------ */
var QUOTE_SHEET = {
  HEAD: ['No', 'Item code', 'Description', '요청 수량', 'Need-by', 'U/P (단가)', 'CUR', 'Vendor Qty', 'UOM', 'MFG', 'MOQ', 'Lead Time', 'Shelf Life', 'Supplier Remarks', '대체 P/N (제안 시)'],
  FIXED: 5, WIDTHS: [40, 130, 190, 90, 150, 100, 60, 90, 60, 160, 80, 90, 110, 260, 140]
};
/** 견적요청서 품목 → 시트 값 (머리글 + 품목 줄). Vendor Qty·UOM 은 요청 값으로 미리 채움 */
function quoteSheetRows_(items) {
  var need = function (it) {
    var ps = it.parts && it.parts.length > 1 ? it.parts : null;
    return ps ? ps.map(function (p) { var d = toDate_(p.needBy); return (d ? fmtDate_(d) : 'ASAP') + '(' + qtyText_(p.qty) + ')'; }).join(', ')
      : (toDate_(it.needBy) ? fmtDate_(toDate_(it.needBy)) : 'ASAP');
  };
  return [QUOTE_SHEET.HEAD.slice()].concat(items.map(function (it, i) {
    var qty = Number(toNumber_(it.qty)) || 0;
    return [i + 1, String(it.item || ''), String(it.desc || it.name || ''), qty, need(it), '', '', qty, String(it.uom || ''), '', '', '', '', '', ''];
  }));
}
/** 시트 탭 이름 (금지 글자 빼고, 겹치면 번호) */
function sheetTabName_(name, used) {
  var base = String(name || '업체').replace(/[\[\]:*?\/\\']/g, ' ').replace(/\s+/g, ' ').trim().slice(0, 90) || '업체', n = base, k = 2;
  while (used[n.toLowerCase()]) n = base + ' (' + (k++) + ')';
  used[n.toLowerCase()] = 1;
  return n;
}

/* ------------------------------------------------------------------
 * Spot 견적 구매내역서 (템플릿: templates/Spot_구매내역서_템플릿.xlsx)
 *   견적종합   품목마다 업체 수(N)만큼 줄. A 선정 체크 · B 검토 문구 · AD~AN 업체 견적
 *   구매내역서 견적종합에서 A=TRUE 인 줄을 찾아 선정 결과, 오른쪽은 업체별 비교(업체마다 4칸)
 *   전체구매요약 K열(L/I)을 바꾸면 순서가 바뀜 (L=K+10 → 구매내역서 행)
 * ------------------------------------------------------------------ */
var SPOT = {
  SUMMARY: '전체구매요약', DETAIL: '구매내역서', QUOTE: '견적종합', PROTO: '_proto',
  P_SUM_ROW: 1, P_SUM_CUR1: 2, P_SUM_CUR: 3, P_SUM_TOTAL: 4, P_SUM_NOTE: 5, P_DET_ROW: 11, P_Q_ROW: 21,
  Q_FIRST: 5, Q_M0: 12, Q_LAST: 49,           // 견적종합: 5행부터, 월 L~W, AV SUPPLIER · AW SITE 까지
  Q_NBMODE: 39, Q_NBADJ: 40, Q_SHELF: 41, Q_REMARK: 42, Q_RATE0: 44,   // AM Need-by 구분 · AN 조정 Need-by (Lead Time 뒤) · AO Shelf · AP Remarks · AR~AU 환율
  Q_SUP: 48, Q_SITE: 49,
  NB_SAME: '소요제기와 동일', NB_ADJ: 'L/T 고려하여 Need-by 조정',
  D_FIRST: 11, D_NEED: 23, D_QTY: 24, D_UOM: 25, D_TAX: 26, D_SUP: 27, D_SITE: 28,   // 선정 결과 뒤: W Need-by · X 수량 · Y UOM · Z Tax Code · AA SUPPLIER · AB SITE
  D_V0: 29, D_LAST: 108, MAX_VENDORS: 20,           // 업체별 비교 칸은 AC 부터 (업체마다 4칸)
  CURS: ['USD', 'EUR', 'JPY', 'SGD', 'KRW'],
  RATE_COL: { USD: 'P', JPY: 'Q', EUR: 'R', SGD: 'S' }   // 구매내역서 3행 환율
};

/** 수식 안의 글자: 줄바꿈은 CHAR(10) */
function fStr_(t) { return '"' + String(t).replace(/"/g, '""').split('\n').join('"&CHAR(10)&"') + '"'; }
/**
 * 구매내역서 W Need-by · X 수량 수식 (key = 선정 & L/I)
 *   AM 이 'L/T 고려하여 Need-by 조정' 이고 AN 이 날짜면 W = 그 날짜 · X = 소요제기 수량 합계,
 *   아니면 소요제기 Need-by · 수량 (여러 건이면 줄마다, 같은 줄끼리 짝) · 선정 전에도 소요제기 그대로
 */
function needByFormulas_(key, QR, needs, reqQty) {
  var req = Number(toNumber_(reqQty)) || 0;
  var dates = needs.length ? needDates_(needs) : 'ASAP', qtys = needs.length > 1 ? needQtys_(needs) : null;
  var m = function (col) { return 'INDEX(' + QR + '$' + col + ':$' + col + ', MATCH(' + key + ', ' + QR + '$D:$D, 0))'; };
  var adj = 'IFERROR(AND(' + m('AM') + '="' + SPOT.NB_ADJ + '", ISNUMBER(' + m('AN') + ')), FALSE)';
  return {
    date: '=IF(' + adj + ', TEXT(' + m('AN') + ', "yyyy-mm-dd"), ' + fStr_(dates) + ')',
    qty: qtys ? '=IF(' + adj + ', ' + req + ', ' + fStr_(qtys) + ')' : req
  };
}
/**
 * items: [{item, name, desc, material, qpl, uom, remark, qty, needBy(Date), program,
 *          prev: {year, qty, cur, price},
 *          quotes: {업체명: {sel, review, qty, mfg, uom, price('NO BID' 가능), cur, moq, lt, shelf, remark}}}]
 * vendors: 견적종합·비교 칸에 넣을 업체 이름 순서, rates: {USD, JPY, EUR, SGD}, base: 작성일
 */
function buildSpotPlan_(items, vendors, rates, base, schedule, extra) {
  var ops = [], N = vendors.length, n = items.length;
  if (!N) throw new Error('견적을 받은 업체가 없습니다.');
  if (N > SPOT.MAX_VENDORS) throw new Error('업체는 ' + SPOT.MAX_VENDORS + '곳까지 넣을 수 있습니다.');
  var add = function (o) { ops.push(o); };
  var set = function (s, r, c, v) { add({ op: 'set', s: s, r: r, c: c, v: v }); };
  var Q = SPOT.QUOTE, D = SPOT.DETAIL, S = SPOT.SUMMARY;
  var A = colA_, QR = "'" + Q + "'!", DR = "'" + D + "'!";
  var num = function (v) { var x = toNumber_(v); return x === null ? (v === undefined || v === null ? '' : String(v).trim()) : x; };
  var XC = (extra && extra.costs) || {}, xlines = extraLines_(XC, vendors), noted = {};   // 업체 추가 비용 (선택)

  // 견적종합에 나온 통화 (선정과 상관없이 업체 견적·계약 품목의 CUR · 추가 비용 통화), 순서는 USD·EUR·JPY·SGD·KRW
  var usedSet = {};
  xlines.forEach(function (x) { usedSet[x.cur] = 1; });
  items.forEach(function (it) {
    if (it.fixed && it.fixed.cur) usedSet[String(it.fixed.cur).toUpperCase()] = 1;
    Object.keys(it.quotes || {}).forEach(function (v) { var q = it.quotes[v] || {}; if (q.cur && !q.noReply && vendors.indexOf(v) >= 0) usedSet[String(q.cur).toUpperCase()] = 1; });   // 구매내역서에 넣는 업체만
  });
  var usedCurs = SPOT.CURS.filter(function (c) { return usedSet[c]; });
  if (!usedCurs.length) usedCurs = ['USD'];

  /* ---------- 견적종합 ---------- */
  var RANKEND = SPOT.Q_FIRST + items.reduce(function (t, it) { return t + (it.fixed ? 1 : N); }, 0) - 1;
  var m0 = rfqStart_(items, base);   // 견적요청서와 같은 월 칸 (가장 이른 Need-by 달부터 12개월)
  for (var k = 0; k < 12; k++) set(Q, 3, SPOT.Q_M0 + k, { date: fmtDate_(new Date(m0.getFullYear(), m0.getMonth() + k, 1)) });
  // 품목마다 줄: 견적 품목은 업체 수(N)만큼, 계약 품목(it.fixed)은 계약 업체 한 줄 (미리 선정)
  var qRow = SPOT.Q_FIRST, groupEnds = [];
  items.forEach(function (it, i) {
    var mq = rfqMonthQty_(m0, it), fx = it.fixed;
    (fx ? [fx.vendor] : vendors).forEach(function (v) {
      var r = qRow++, q = fx ? { sel: true, review: fx.reason, qty: it.qty, mfg: fx.mfg || '', uom: it.uom, price: fx.price, cur: fx.cur, lt: fx.lt, moq: fx.moq } : (it.quotes || {})[v] || {};
      add({ op: 'fmt', s: Q, r: r, from: SPOT.P_Q_ROW, c1: 1, c2: SPOT.Q_LAST, fs: SPOT.PROTO });
      set(Q, r, 1, !!q.sel);
      if (q.review) set(Q, r, 2, txt_(q.review));
      set(Q, r, 3, '=E' + r + '&AD' + r);   // 찾기 키: L/I & 업체 (같은 자재 여러 줄도 줄마다)
      set(Q, r, 4, '=A' + r + '&E' + r);    // 찾기 키: 선정(TRUE) & L/I
      set(Q, r, 5, i + 1);
      set(Q, r, 6, txt_(it.item));
      set(Q, r, 7, txt_(it.desc || it.name || ''));
      set(Q, r, 8, txt_(it.material || ''));
      set(Q, r, 9, txt_(it.qpl || ''));
      set(Q, r, 10, txt_(it.uom || ''));
      set(Q, r, 11, txt_(it.remark === undefined ? RFQ.REMARK : it.remark));
      Object.keys(mq).forEach(function (k2) { if (mq[k2]) set(Q, r, SPOT.Q_M0 + Number(k2), mq[k2]); });
      set(Q, r, 24, '=AE' + r);
      set(Q, r, 25, '=IF(OR(Z' + r + '="", Z' + r + '="NO BID"), "", COUNTA(L' + r + ':W' + r + '))');
      set(Q, r, 26, '=AH' + r);
      set(Q, r, 27, '=IF(Z' + r + '="NO BID", "NO BID", IF(AND(ISNUMBER(Z' + r + '), ISNUMBER(X' + r + ')), Z' + r + '*X' + r + ', ""))');
      // 원화가격: 통화별 환율(AR~AU 2행) 곱하기. 중첩 IF (모든 프로그램에서 계산됨)
      var amt = 'AE' + r + '*AH' + r, cur = 'AI' + r;
      set(Q, r, 28, '=IF(AND(ISNUMBER(AE' + r + '), ISNUMBER(AH' + r + ')), IF(' + cur + '="KRW", ' + amt + ', IF(' + cur + '="USD", ' + amt + '*$AR$2, IF(' +
        cur + '="JPY", ' + amt + '*$AS$2, IF(' + cur + '="EUR", ' + amt + '*$AT$2, IF(' + cur + '="SGD", ' + amt + '*$AU$2, ""))))), "")');
      // 순위: 같은 품목(E열 L/I) 안에서 원화가격이 낮은 순
      set(Q, r, 29, '=IF(AB' + r + '="", "", COUNTIFS($E$' + SPOT.Q_FIRST + ':$E$' + RANKEND + ', E' + r + ', $AB$' + SPOT.Q_FIRST + ':$AB$' + RANKEND + ', "<"&AB' + r + ')+1)');
      set(Q, r, 30, txt_(v));
      var put = function (c, x) { if (x !== undefined && x !== null && String(x).trim() !== '') set(Q, r, c, txt_(x)); };   // 업체가 적은 값 (수식 아님)
      if (q.noReply) q = { qty: q.qty, uom: q.uom, price: 'NO BID', remark: q.remark || '회신 없음' };   // 회신 없음 = NO BID 로 회색 줄
      var xv = fx ? null : XC[v], nobid = isNoBid_(q.price);
      var vat = xv && xv.vat && !nobid && toNumber_(q.price) !== null;   // VAT 포함 견적: VAT 제외(/1.1) 단가로 비교 · 기재
      var rmk = [q.remark || '', q.alt ? '대체품 제안: ' + q.alt : '', vat ? 'VAT 포함 견적 ' + qtyText_(toNumber_(q.price)) + ' → VAT 제외 /1.1' : '',
        xv && !noted[v] && !q.noReply && !nobid ? extraNote_(xv) : ''].filter(function (t) { return String(t).trim(); }).join(' / ');
      if (xv && !q.noReply && !nobid) noted[v] = 1;   // 추가 비용 · 최소주문은 그 업체가 견적 낸 첫 줄에만
      put(31, num(q.qty)); put(32, q.mfg); put(33, q.uom);
      put(34, nobid ? 'NO BID' : vat ? exVat_(q.price) : num(q.price));
      put(35, q.cur ? String(q.cur).toUpperCase() : ''); put(37, q.moq); put(38, q.lt); put(SPOT.Q_SHELF, q.shelf); put(SPOT.Q_REMARK, rmk);
      // AM Need-by 구분 · AN 조정 Need-by: 견적이 있는 줄만 (L/T 때문에 바꾼 날짜가 있으면 조정)
      var quoted = fx || (String(q.price == null ? '' : q.price).trim() && !isNoBid_(q.price));
      var adj = !fx && q.nbMode === 'adj' && toDate_(q.nbAdj);
      if (quoted) set(Q, r, SPOT.Q_NBMODE, adj ? SPOT.NB_ADJ : SPOT.NB_SAME);
      if (adj) set(Q, r, SPOT.Q_NBADJ, { date: fmtDate_(adj) });
      set(Q, r, 36, '=IF(AND(ISNUMBER(AE' + r + '), ISNUMBER(AH' + r + ')), AE' + r + ' * AH' + r + ', "")');
      var vi = vendorOf_(extra && extra.vendorInfo, v);   // 업체정보 탭 SUPPLIER · SITE
      if (vi.supplier) set(Q, r, SPOT.Q_SUP, vi.supplier);
      if (vi.site) set(Q, r, SPOT.Q_SITE, vi.site);
    });
    groupEnds.push(qRow - 1);   // 이 품목(L/I)의 마지막 줄
  });
  var qLast = qRow - 1;
  if (qLast >= SPOT.Q_FIRST) {
    add({ op: 'checkbox', s: Q, r1: SPOT.Q_FIRST, r2: qLast, c: 1 });
    // 조건부 서식: 선정(A=TRUE) 노란 줄, NO BID·회신 없음 회색 줄 (회색이 먼저)
    // A~AP 와 AV·AW (사이 AQ~AU 는 환율 칸 아래 빈 칸이라 색칠하지 않음)
    add({ op: 'list', s: Q, r1: SPOT.Q_FIRST, r2: qLast, c: SPOT.Q_NBMODE, items: [SPOT.NB_SAME, SPOT.NB_ADJ] });
    [[1, SPOT.Q_REMARK], [SPOT.Q_SUP, SPOT.Q_SITE]].forEach(function (cc) {
      add({ op: 'cf', s: Q, r1: SPOT.Q_FIRST, c1: cc[0], r2: qLast, c2: cc[1], formula: '=$A' + SPOT.Q_FIRST + '=TRUE', bg: '#ffff00' });
      add({ op: 'cf', s: Q, r1: SPOT.Q_FIRST, c1: cc[0], r2: qLast, c2: cc[1], formula: '=$AH' + SPOT.Q_FIRST + '="NO BID"', bg: '#d9d9d9', font: '#7f7f7f' });
    });
  }
  // 테두리: X~AP (업체 견적 칸) 은 서식 복사만으로 테두리가 빠지는 경우가 있어 직접 그림. X 왼쪽은 굵게
  if (qLast >= SPOT.Q_FIRST) {
    add({ op: 'border', s: Q, r1: SPOT.Q_FIRST, c1: 24, r2: qLast, c2: SPOT.Q_REMARK });
    add({ op: 'border', s: Q, r1: SPOT.Q_FIRST, c1: 24, r2: qLast, c2: 24, edge: 'left', style: 'medium' });
    add({ op: 'border', s: Q, r1: SPOT.Q_FIRST, c1: SPOT.Q_SUP, r2: qLast, c2: SPOT.Q_SITE });
    // 품목(1번 · 2번 …) 사이 경계를 굵게: 같은 품목의 업체 줄끼리 묶여 보이게 (A~AP, AV~AW)
    groupEnds.forEach(function (gr) {
      add({ op: 'bottom', s: Q, r: gr, c1: 1, c2: SPOT.Q_REMARK, style: 'medium' });
      add({ op: 'bottom', s: Q, r: gr, c1: SPOT.Q_SUP, c2: SPOT.Q_SITE, style: 'medium' });
    });
  }
  add({ op: 'freeze', s: Q, rows: 4, cols: 7 });

  /* ---------- 구매내역서 ---------- */
  set(D, 2, 15, { date: fmtDate_(base) });
  // 통화: 견적종합에 나온 통화만 (구매내역서 통화 합계·환율 칸, 전체구매요약 CUR 별 합계 모두)
  ['USD', 'JPY', 'EUR', 'SGD'].forEach(function (c, i) {
    var on = usedCurs.indexOf(c) >= 0;
    set(D, 2, 16 + i, on ? c : '');
    set(D, 3, 16 + i, on && Number(rates[c]) > 0 ? Number(rates[c]) : '');
    set(Q, 1, SPOT.Q_RATE0 + i, on ? c : '');
    if (!on) set(Q, 2, SPOT.Q_RATE0 + i, '');
  });
  var rateOf = { USD: '$P$3', JPY: '$Q$3', EUR: '$R$3', SGD: '$S$3' };
  for (var cr = 0; cr < 5; cr++) {   // K2:M6 통화 합계 (템플릿 칸 그대로, 쓴 통화만 위에서부터)
    var cc = usedCurs[cr];
    set(D, 2 + cr, 12, cc || '');
    set(D, 2 + cr, 13, cc ? '=SUMIF($K$' + SPOT.D_FIRST + ':$K$1000,"' + cc + '",$M$' + SPOT.D_FIRST + ':$M$1000)' : '');
    if (cc) add({ op: 'nf', s: D, r: 2 + cr, c: 13, f: curFmt_(cc) });
  }
  set(D, 7, 13, usedCurs.length ? '=' + usedCurs.map(function (c, k2) { return 'M' + (2 + k2) + (c === 'KRW' ? '' : '*' + rateOf[c]); }).join('+') : 0);
  vendors.forEach(function (v, j) { set(D, 8, SPOT.D_V0 + j * 4, v); });
  var dLast = SPOT.D_FIRST + n - 1;
  items.forEach(function (it, i) {
    var r = SPOT.D_FIRST + i, p = it.prev || {};
    // 찾기 수식: INDEX/MATCH (구글 시트·엑셀 모두 동작). col 'F:H' = F열에서 찾아 H열 값
    // text: 글자 칸은 &"" 를 붙여 빈 칸이 0 으로 보이지 않게
    var xl = function (key, col, dflt, text) {
      var k = col.split(':')[0], v = col.split(':')[1];
      return '=IFERROR(INDEX(' + QR + '$' + v + ':$' + v + ', MATCH(' + key + ', ' + QR + '$' + k + ':$' + k + ', 0))' + (text ? '&""' : '') + ', "' + (dflt || '') + '")';
    };
    add({ op: 'fmt', s: D, r: r, from: SPOT.P_DET_ROW, c1: 1, c2: SPOT.D_V0 + N * 4 - 1, fs: SPOT.PROTO });
    var needs = rfqParts_(it).map(function (p2) { return { needBy: p2.needBy, qty: p2.qty }; });
    add({ op: 'height', s: D, r: r, pt: Math.max(57, 15 * needs.length) });
    set(D, r, 1, i + 1);
    // 견적종합에서 이 품목(E열 = L/I)의 첫 줄
    set(D, r, 2, '=IFERROR(INDEX(' + QR + '$F:$F, MATCH($A' + r + ', ' + QR + '$E:$E, 0)), "")');
    set(D, r, 3, '=IFERROR(INDEX(' + QR + '$G:$G, MATCH($A' + r + ', ' + QR + '$E:$E, 0)), "")');
    set(D, r, 4, xl('$B' + r, 'F:H', '미정', true));
    set(D, r, 5, xl('$B' + r, 'F:J', '미정', true));
    [p.year, p.qty, p.cur, p.price].forEach(function (x, k2) { if (x !== undefined && x !== null && String(x).trim() !== '') set(D, r, 6 + k2, k2 === 2 ? String(x).toUpperCase() : num(x)); });
    set(D, r, 10, '=Q' + r); set(D, r, 11, '=T' + r); set(D, r, 12, '=R' + r);
    set(D, r, 13, '=IF(ISNUMBER(L' + r + '), J' + r + ' * L' + r + ', "")');
    if (it.program) set(D, r, 14, txt_(it.program)); else add({ op: 'bg', s: D, r: r, c: 14, color: TPL.FILL });
    var key = 'TRUE&$A' + r;   // 이 줄(L/I)에서 선정한 업체
    set(D, r, 15, xl(key, 'D:B', '', true));
    set(D, r, 16, xl(key, 'D:AD', '미정', true));
    set(D, r, 17, xl(key, 'D:X')); set(D, r, 18, xl(key, 'D:AH')); set(D, r, 19, xl(key, 'D:AJ'));
    set(D, r, 20, xl(key, 'D:AI', '', true)); set(D, r, 21, xl(key, 'D:AL', '', true)); set(D, r, 22, xl(key, 'D:AP', '', true));
    // W Need-by · X 수량: 선정한 업체 줄의 AM 이 조정이면 AN 날짜 · 소요제기 수량 합계, 아니면 소요제기 Need-by · 수량 (여러 건이면 줄마다)
    //   X 칸 색: 업체 구매수량(Q)이 소요제기 수량과 다르면 빨강, 업체 MOQ 보다 적으면 주황 (시트에서 선정을 바꿔도 따라감)
    var nb = needByFormulas_(key, QR, needs, it.qty);
    set(D, r, SPOT.D_NEED, nb.date); set(D, r, SPOT.D_QTY, nb.qty);
    add({ op: 'wrap', s: D, r: r, c: SPOT.D_NEED }); add({ op: 'wrap', s: D, r: r, c: SPOT.D_QTY });
    var X = A(SPOT.D_QTY) + r, qv = 'IFERROR(VALUE($Q' + r + '&""), "")', req = Number(toNumber_(it.qty)) || 0;
    var moqOf = 'IFERROR(VALUE(INDEX(INDIRECT("\'' + Q + '\'!AK:AK"), MATCH(TRUE&$A' + r + ', INDIRECT("\'' + Q + '\'!D:D"), 0))&""), "")';
    add({ op: 'cf', s: D, r1: r, c1: SPOT.D_QTY, r2: r, c2: SPOT.D_QTY, formula: '=AND(ISNUMBER(' + qv + '), ISNUMBER(' + moqOf + '), ' + qv + '<' + moqOf + ')', bg: TPL.MOQ_FILL, font: '#9c5700' });
    add({ op: 'cf', s: D, r1: r, c1: SPOT.D_QTY, r2: r, c2: SPOT.D_QTY, formula: '=AND(ISNUMBER(' + qv + '), ' + qv + '<>' + req + ')', bg: TPL.DIFF_FILL, font: '#c00000' });
    // X UOM(선정 업체 견적) · Y Tax Code(소요제기) · Z SUPPLIER · AA SITE (견적종합에서 선정한 업체)
    set(D, r, SPOT.D_UOM, xl(key, 'D:AG', '', true));
    if (String(it.taxCode || '').trim()) set(D, r, SPOT.D_TAX, String(it.taxCode).trim());
    set(D, r, SPOT.D_SUP, xl(key, 'D:AV', '', true));
    set(D, r, SPOT.D_SITE, xl(key, 'D:AW', '', true));
    vendors.forEach(function (v, j) {
      var c = SPOT.D_V0 + j * 4, vk = '$A' + r + '&' + A(c) + '$8';   // 이 줄(L/I) & 업체
      ['AH', 'AI', 'AL', 'AP'].forEach(function (src, k3) {
        set(D, r, c + k3, '=IFERROR(INDEX(' + QR + '$' + src + ':$' + src + ', MATCH(' + vk + ', ' + QR + '$C:$C, 0))' + (k3 ? '&""' : '') + ', "")');
      });
    });
  });
  // 업체 추가 비용 (선택): 품목 아래 업체 · 통화마다 한 줄. 그 업체를 견적종합에서 한 품목이라도 선정했을 때만 금액
  //   (시트에서 선정을 바꿔도 따라감) → 통화 합계 · 총 합계 · 전체구매요약에 같이 들어감
  xlines.forEach(function (x, j) {
    var r = SPOT.D_FIRST + n + j, vq = String(x.vendor).replace(/"/g, '""'), names = x.names.join(' · ');
    add({ op: 'fmt', s: D, r: r, from: SPOT.P_DET_ROW, c1: 1, c2: SPOT.D_V0 + N * 4 - 1, fs: SPOT.PROTO });
    add({ op: 'height', s: D, r: r, pt: 30 });
    set(D, r, 2, '추가 비용'); set(D, r, 3, txt_(names)); set(D, r, 4, txt_('추가 비용 · ' + names));
    set(D, r, 10, 1); set(D, r, 11, x.cur);
    set(D, r, 12, '=IF(COUNTIFS(' + QR + '$A:$A, TRUE, ' + QR + '$AD:$AD, "' + vq + '")>0, ' + x.amount + ', 0)');
    set(D, r, 13, '=IF(ISNUMBER(L' + r + '), J' + r + ' * L' + r + ', "")');
    set(D, r, 15, '추가 비용'); set(D, r, 16, txt_(x.vendor)); set(D, r, 17, 1); set(D, r, 18, '=L' + r); set(D, r, 19, '=L' + r); set(D, r, 20, x.cur);
    set(D, r, 22, txt_('선정하면 들어감 · ' + names));
    [12, 13, 18, 19].forEach(function (c) { add({ op: 'nf', s: D, r: r, c: c, f: curFmt_(x.cur) }); });
  });
  dLast += xlines.length;
  var used = SPOT.D_V0 + N * 4;   // 고른 업체 수만큼만 남기고 오른쪽 비교 칸은 지움
  if (n) add({ op: 'border', s: D, r1: SPOT.D_FIRST, c1: 1, r2: dLast, c2: used - 1 });   // 표 전체 테두리 (업체 비교 칸 포함)
  if (used <= SPOT.D_LAST) add({ op: 'deleteCols', s: D, c: used, n: SPOT.D_LAST - used + 1 });
  add({ op: 'freeze', s: D, rows: 0, cols: 5 });

  /* ---------- 전체구매요약 ---------- */
  var iLast = 4 + n, sLast = 4 + n + xlines.length;   // 품목 줄 · 추가 비용 줄(있으면)
  items.concat(xlines).forEach(function (it, i) {
    var r = 5 + i, vl = function (col) { return '=INDEX(' + DR + '$B:$V, $L' + r + ', ' + col + '$2)'; };   // L열 = 구매내역서 행 (같은 자재 여러 줄도 그 줄 값), B~V 에서 2행 번호 열
    var isX = i >= n;
    add({ op: 'fmt', s: S, r: r, from: SPOT.P_SUM_ROW, c1: 1, c2: 16, fs: SPOT.PROTO });
    add({ op: 'height', s: S, r: r, pt: 30 });
    set(S, r, 3, isX ? '추가' : i + 1);
    set(S, r, 4, '=N' + r);
    set(S, r, 5, vl('E'));
    set(S, r, 6, isX ? '' : '=COUNTIF($N$5:$N$' + iLast + ', N' + r + ')');   // 품목수: 추가 비용 줄은 세지 않음
    set(S, r, 7, vl('G')); set(S, r, 8, vl('H')); set(S, r, 9, vl('I')); set(S, r, 10, vl('J'));
    set(S, r, 11, i + 1);                       // L/I: 바꾸면 순서가 바뀜
    set(S, r, 12, '=K' + r + '+' + (SPOT.D_FIRST - 1));
    set(S, r, 14, '=INDIRECT("' + DR.replace(/"/g, '""') + 'P" & L' + r + ')');
    set(S, r, 15, '=INDIRECT("' + DR.replace(/"/g, '""') + 'K" & L' + r + ')');
    set(S, r, 16, '=INDIRECT("' + DR.replace(/"/g, '""') + 'B" & L' + r + ')');
  });
  var r0 = sLast + 1, rng = function (c) { return '$' + c + '$5:$' + c + '$' + sLast; };
  // CUR 별 합계: 견적종합에 나온 통화만 (KRW 도 쓸 때만)
  var curs = usedCurs;
  var curRow = {};
  curs.forEach(function (c, k4) {
    curRow[c] = r0 + k4;
    var r = r0 + k4;
    add({ op: 'fmt', s: S, r: r, from: k4 ? SPOT.P_SUM_CUR : SPOT.P_SUM_CUR1, c1: 1, c2: 16, fs: SPOT.PROTO });
    add({ op: 'height', s: S, r: r, pt: 22.5 });
    set(S, r, 8, c);
    set(S, r, 9, '=SUMIF(' + rng('H') + ', H' + r + ', ' + rng('I') + ')');
    add({ op: 'nf', s: S, r: r, c: 9, f: curFmt_(c) });
    add({ op: 'merge', s: S, r1: r, c1: 9, r2: r, c2: 10 });
  });
  var rEnd = r0 + curs.length - 1;
  set(S, r0, 3, 'CUR 별 합계');
  add({ op: 'merge', s: S, r1: r0, c1: 3, r2: rEnd, c2: 5 });
  set(S, r0, 6, n); add({ op: 'merge', s: S, r1: r0, c1: 6, r2: rEnd, c2: 6 });
  set(S, r0, 7, '=SUM(G5:G' + iLast + ')'); add({ op: 'merge', s: S, r1: r0, c1: 7, r2: rEnd, c2: 7 });
  var rT = rEnd + 1, rc = function (c) { return DR + '$' + SPOT.RATE_COL[c] + '$3'; };
  add({ op: 'fmt', s: S, r: rT, from: SPOT.P_SUM_TOTAL, c1: 1, c2: 16, fs: SPOT.PROTO });
  add({ op: 'height', s: S, r: rT, pt: 22.5 });
  set(S, rT, 3, '총 합계 (KRW 표기)');
  add({ op: 'merge', s: S, r1: rT, c1: 3, r2: rT, c2: 8 });
  set(S, rT, 9, '=' + curs.map(function (c) { return 'I' + curRow[c] + (c === 'KRW' ? '' : '*' + rc(c)); }).join('+'));
  add({ op: 'merge', s: S, r1: rT, c1: 9, r2: rT, c2: 10 });
  add({ op: 'fmt', s: S, r: rT + 1, from: SPOT.P_SUM_NOTE, c1: 1, c2: 16, fs: SPOT.PROTO });
  var fx = curs.filter(function (c) { return c !== 'KRW'; });
  if (fx.length) set(S, rT + 1, 3, '="*적용환율 (KRW)  ' + fx.map(function (c) { return c + ' "&TEXT(' + rc(c) + ',"#,##0.00")'; }).join('&" · '));

  /* ---------- 구매일정 · 사업부 담당 확인 (계약 구매내역서와 같음) ---------- */
  return ops.concat(scheduleConfirmOps_(base, schedule, extra));
}

/* ------------------------------------------------------------------
 * HW(하드웨어 · 표준부품) 견적 구매내역서
 * 템플릿: templates/HW_구매내역서_템플릿.xlsx (tools/build_hw_template.py)
 *   견적 종합: 2행 머리글, 3행부터 자재마다 구매내역서에 넣는 업체 줄 (견적 없음 · NO BID · 회신 없음도 회색 줄로).
 *     A 선정(체크박스) · B = P/N&Supplier · C 선정 키 = 체크하면 "Y"&P/N (아니면 P/N) ·
 *     D L/I · E P/N · F Part Name · G PO Qty · H UOM · I U/P · J Lead Time · K MOQ · L MFG(QPL) · M Need by date ·
 *     N Quality Doc · O NOTE · P Program · Q Supplier · R 검토 조건(목록) · S CUR
 *   구매내역서: 3·4행 머리글, 6행부터 자재마다 한 줄. 금번 구매 · 선정 결과는 견적 종합의 "Y"&P/N(선정 키) 줄을 찾아 옴,
 *     R 부터 업체마다 3칸(U/P · Delivery · Remark), 업체 칸 다음 열 CUR(선정 업체 통화)
 *   구매요약: 3행 머리글, 4행부터 업체마다 두 줄(업체명 / (공급사, 국가)), 합계 · 원화 합계
 *   구매일정계획: 2행 연도 · 3행 월(분기) · 4~8행 막대 / 사업부담당확인: B1 품의 제목
 * 선정은 시트 견적 종합 A열 체크로도 바꿀 수 있음 (자재마다 한 줄만 체크)
 * ------------------------------------------------------------------ */
/* 주의: 구글 시트로 바꾼 템플릿의 숨김 _proto 탭은 값이 없는 열을 Z(26)까지만 남김 → _proto 에서는 1~26열만 서식 원본으로 씀 */
var HW = {
  SUMMARY: '구매요약', DETAIL: '구매내역서', QUOTE: '견적 종합', SCHEDULE: '구매일정계획', CONFIRM: '사업부담당확인', DATA: '데이터', PROTO: '_proto',
  P_SUM1: 1, P_SUM2: 2, P_SUM_TOTAL: 3, P_SUM_KRW: 4, P_DET_ROW: 11, P_DET_CUR: 12, P_DET_KRW: 13, P_Q_ROW: 21,
  Q_FIRST: 3, Q_LAST: 19, D_FIRST: 6, D_V0: 18, D_GROUPS: 16, D_CUR0: 66, S_FIRST: 4, MAX_VENDORS: 20,
  REASON_LOW: '최저단가', REASON_ONE: '단일견적', REASON_CONTRACT: '장기 계약가'
};
/** 시트에 쓸 업체 이름: 업체정보 SUPPLIER(정식 이름)가 있고 다른 업체와 겹치지 않으면 그 이름, 아니면 업체명 */
function hwNames_(vendors, vendorInfo) {
  var raw = vendors.map(function (v) { return String(vendorOf_(vendorInfo, v).supplier || '').trim() || v; });
  return vendors.map(function (v, i) {
    var dup = raw.some(function (x, j) { return j !== i && x.toUpperCase() === raw[i].toUpperCase(); });
    return dup ? v : raw[i];
  });
}
/** HW 양식은 자재마다 한 줄 (견적 종합 "Y"&P/N 로 찾음) — 나눈 줄 · 같은 P/N 두 줄이면 만들지 않음 */
function hwCheckLines_(items) {
  var seen = {}, bad = [];
  items.forEach(function (it) {
    var k = itemKey_(it.item);
    if (it.part !== undefined || it.sk !== undefined || (k && seen[k])) { if (bad.indexOf(it.item) < 0) bad.push(it.item); }
    if (k) seen[k] = 1;
  });
  if (bad.length) throw new Error('HW 양식은 자재마다 한 줄입니다. Need-by별 · 업체별 수량으로 나눈 줄을 합친 뒤 만들어 주세요 (' + bad.slice(0, 5).join(', ') + (bad.length > 5 ? ' …' : '') + '). 나눈 줄이 꼭 필요하면 기본 양식으로 만드세요.');
}
/** 'yyyy.mm.dd' (여러 건이면 줄마다, 수량 함께) */
function hwNeedText_(it) {
  var ps = rfqParts_(it), f = function (d) { var x = toDate_(d); return x ? fmtDate_(x).replace(/-/g, '.') : 'ASAP'; };
  if (ps.length < 2) return f(ps.length ? ps[0].needBy : it.needBy);
  return ps.map(function (p) { return f(p.needBy) + ' (' + qtyText_(p.qty) + ')'; }).join('\n');
}
function buildHwPlan_(items, vendors, rates, base, schedule, extra) {
  extra = extra || {};
  var ops = [], N = vendors.length, n = items.length;
  if (!N) throw new Error('견적을 받은 업체가 없습니다.');
  if (N > HW.MAX_VENDORS) throw new Error('HW 양식에는 업체를 ' + HW.MAX_VENDORS + '곳까지 넣을 수 있습니다. 회신 없음 업체를 빼고 만들어 주세요.');
  hwCheckLines_(items.filter(function (it) { return !it.fixed; }));
  var add = function (o) { ops.push(o); };
  var set = function (s, r, c, v) { add({ op: 'set', s: s, r: r, c: c, v: v }); };
  var Q = HW.QUOTE, D = HW.DETAIL, S = HW.SUMMARY, A = colA_, QR = "'" + Q + "'!";
  var num = function (v) { var x = toNumber_(v); return x === null ? (v === undefined || v === null ? '' : String(v).trim()) : x; };
  var XC = extra.costs || {}, xlines = extraLines_(XC, vendors), noted = {};
  var names = hwNames_(vendors, extra.vendorInfo), nameOf = {};
  vendors.forEach(function (v, j) { nameOf[v] = names[j]; });
  var quoted = function (q) { var pr = String(q && q.price == null ? '' : q && q.price).trim(); return !!(q && !q.noReply && pr && !isNoBid_(pr) && toNumber_(pr) !== null); };
  var curOfQ = function (q) { return String((q && q.cur) || 'USD').trim().toUpperCase() || 'USD'; };

  // 통화: 견적 낸 업체 · 계약 줄 · 추가 비용 (USD · EUR · JPY · SGD · KRW 순)
  var usedSet = {};
  xlines.forEach(function (x) { usedSet[x.cur] = 1; });
  items.forEach(function (it) {
    if (it.fixed) { usedSet[curOfQ(it.fixed)] = 1; return; }
    vendors.forEach(function (v) { var q = (it.quotes || {})[v]; if (quoted(q)) usedSet[curOfQ(q)] = 1; });
  });
  var usedCurs = SPOT.CURS.filter(function (c) { return usedSet[c]; });
  if (!usedCurs.length) usedCurs = ['USD'];

  /* ---------- 선정: 자재마다 선정한 업체 · 사유 ---------- */
  var pick = items.map(function (it) {
    if (it.fixed) return { v: it.fixed.vendor, q: { sel: true, review: it.fixed.reason || HW.REASON_CONTRACT, qty: it.qty, uom: it.uom, price: it.fixed.price, cur: it.fixed.cur, lt: it.fixed.lt, moq: it.fixed.moq, mfg: it.fixed.mfg }, fixed: true };
    var sel = vendors.filter(function (v) { return ((it.quotes || {})[v] || {}).sel && quoted(it.quotes[v]); })[0];
    return sel ? { v: sel, q: it.quotes[sel] } : null;
  });
  var krwOf = function (q) { var p = toNumber_(q.price), qt = toNumber_(q.qty), c = curOfQ(q), r = c === 'KRW' ? 1 : Number(rates[c]); return p !== null && r > 0 ? p * (qt === null ? 1 : qt) * r : null; };
  var reasonOf = function (it, i) {   // 검토 조건: 적은 검토 문구 · 견적 1곳이면 단일견적 · 최저가면 최저단가
    var pk = pick[i]; if (!pk) return '';
    if (String(pk.q.review || '').trim()) return String(pk.q.review).trim();
    if (pk.fixed) return HW.REASON_CONTRACT;
    var qs = vendors.filter(function (v) { return quoted((it.quotes || {})[v]); });
    if (qs.length === 1) return HW.REASON_ONE;
    var mine = krwOf(pk.q), low = Math.min.apply(null, qs.map(function (v) { var k = krwOf(it.quotes[v]); return k === null ? Infinity : k; }));
    return mine !== null && mine <= low ? HW.REASON_LOW : '';
  };

  /* ---------- 견적 종합: 자재마다 구매내역서에 넣는 업체 줄 (견적 없음 · NO BID · 회신 없음도 회색 줄로 넣음) ---------- */
  var qRow = HW.Q_FIRST, groupEnds = [];
  items.forEach(function (it, i) {
    var rows = it.fixed ? [it.fixed.vendor] : vendors;
    rows.forEach(function (v) {
      var r = qRow++, q0 = it.fixed ? pick[i].q : (it.quotes || {})[v] || {}, sel = !!(pick[i] && pick[i].v === v);
      var q = q0.noReply ? { price: 'NO BID', remark: q0.remark || '회신 없음' } : q0, ok = it.fixed || quoted(q);
      var nobid = isNoBid_(q.price);
      var xv = it.fixed ? null : XC[v], vat = ok && xv && xv.vat;
      add({ op: 'fmt', s: Q, r: r, from: HW.P_Q_ROW, c1: 1, c2: HW.Q_LAST, fs: HW.PROTO });
      set(Q, r, 1, sel);
      set(Q, r, 2, '=E' + r + '&Q' + r);
      set(Q, r, 3, '=IF(A' + r + '=TRUE, "Y"&E' + r + ', E' + r + ')');
      set(Q, r, 4, i + 1);
      set(Q, r, 5, txt_(it.item));
      set(Q, r, 6, txt_(it.desc || it.name || ''));
      var put = function (c, x) { if (x !== undefined && x !== null && String(x).trim() !== '') set(Q, r, c, typeof x === 'number' ? x : txt_(x)); };
      if (ok) put(7, num(q.qty !== undefined && String(q.qty).trim() !== '' ? q.qty : it.qty));
      put(8, q.uom || it.uom);
      put(9, nobid ? 'NO BID' : vat ? exVat_(q.price) : num(q.price));
      if (ok) add({ op: 'nf', s: Q, r: r, c: 9, f: curFmt_(curOfQ(q)) });
      if (ok) { put(10, q.lt); put(11, num(q.moq)); }
      put(12, q.mfg || it.qpl);
      set(Q, r, 13, hwNeedText_(it));
      put(14, it.remark === undefined ? RFQ.REMARK : it.remark);
      var note = [q.remark || '', q.alt ? '대체품 제안: ' + q.alt : '', vat ? 'VAT 포함 견적 ' + qtyText_(toNumber_(q.price)) + ' → VAT 제외 /1.1' : '',
        ok && xv && !noted[v] ? extraNote_({ costs: xv.costs, mov: xv.mov }) : ''].filter(function (t) { return String(t).trim(); }).join(' / ');   // Incoterms 는 구매요약 칸에
      if (ok && xv) noted[v] = 1;
      put(15, note);
      put(16, it.program);
      set(Q, r, 17, txt_(it.fixed ? v : nameOf[v]));
      if (sel) put(18, reasonOf(it, i));
      if (ok) set(Q, r, 19, curOfQ(q));
    });
    if (rows.length) groupEnds.push(qRow - 1);
  });
  var qLast = qRow - 1;
  if (qLast >= HW.Q_FIRST) {
    add({ op: 'checkbox', s: Q, r1: HW.Q_FIRST, r2: qLast, c: 1 });
    add({ op: 'listRange', s: Q, r1: HW.Q_FIRST, r2: qLast, c: 18, ref: "'" + HW.DATA + "'!$D:$D" });
    // 선정(A 체크) 노란 줄 · 견적 없음 · NO BID · 회신 없음 회색 줄 (회색이 먼저) — 시트에서 체크를 바꿔도 따라감
    add({ op: 'cf', s: Q, r1: HW.Q_FIRST, c1: 1, r2: qLast, c2: HW.Q_LAST, formula: '=$A' + HW.Q_FIRST + '=TRUE', bg: '#ffff00' });
    add({ op: 'cf', s: Q, r1: HW.Q_FIRST, c1: 1, r2: qLast, c2: HW.Q_LAST, formula: '=OR($I' + HW.Q_FIRST + '="NO BID", $I' + HW.Q_FIRST + '="")', bg: '#d9d9d9', font: '#7f7f7f' });
    add({ op: 'border', s: Q, r1: HW.Q_FIRST, c1: 1, r2: qLast, c2: HW.Q_LAST });
    groupEnds.forEach(function (gr) { add({ op: 'bottom', s: Q, r: gr, c1: 1, c2: HW.Q_LAST, style: 'medium' }); });   // 자재 사이 경계 굵게
  }

  /* ---------- 구매내역서 ---------- */
  // 업체 칸: 템플릿은 16곳(R~BM). 적으면 남는 칸을 지우고, 많으면 CUR 앞에 3칸씩 넣음 (먼저 해 두고 아래는 최종 위치로 씀)
  var G0 = HW.D_GROUPS, CURC = HW.D_V0 + 3 * N;
  if (N < G0) add({ op: 'deleteCols', s: D, c: HW.D_V0 + 3 * N, n: 3 * (G0 - N) });
  if (N > G0) {
    add({ op: 'insertCols', s: D, c: HW.D_CUR0, n: 3 * (N - G0) });
    for (var gc = HW.D_CUR0; gc < CURC; gc++) {
      [3, 4].forEach(function (hr) { add({ op: 'cellFmt', s: D, r: hr, c: gc, fs: D, fr: hr, fc: HW.D_V0 + (gc - HW.D_CUR0) % 3 }); });
      set(D, 4, gc, ['U/P', 'Delivery', 'Remark'][(gc - HW.D_CUR0) % 3]);
    }
  }
  vendors.forEach(function (v, j) {
    var c = HW.D_V0 + 3 * j;
    add({ op: 'unmerge', s: D, r1: 3, c1: c, r2: 3, c2: c + 2 });
    add({ op: 'merge', s: D, r1: 3, c1: c, r2: 3, c2: c + 2 });
    set(D, 3, c, txt_(nameOf[v]));
  });
  add({ op: 'unmerge', s: D, r1: 3, c1: CURC, r2: 4, c2: CURC });
  add({ op: 'merge', s: D, r1: 3, c1: CURC, r2: 4, c2: CURC });
  set(D, 3, CURC, 'CUR');
  // 업체 이름 목록(머리글 칸 목록): 데이터 탭 A열
  names.forEach(function (nm, j) { set(HW.DATA, j + 1, 1, txt_(nm)); });
  // 줄 순서: 선정한 자재(업체 순서 → L/I), 그다음 아직 선정하지 않은 자재
  var order = items.map(function (it, i) { return i; });
  var vIdx = function (i) { var pk = pick[i]; if (!pk) return 1e9; var k = vendors.indexOf(pk.v); return k < 0 ? 1e8 : k; };
  order.sort(function (a, b) { return (vIdx(a) - vIdx(b)) || (a - b); });
  var dRow = function (k) { return HW.D_FIRST + k; };
  order.forEach(function (i, k) {
    var it = items[i], r = dRow(k), p = it.prev || {}, key = '"Y"&$B' + r, pk = pick[i];
    var lk = function (rng, col, dflt) { return '=IFERROR(VLOOKUP(' + key + ', ' + QR + rng + ', ' + col + ', FALSE), ' + (dflt === undefined ? '""' : dflt) + ')'; };
    add({ op: 'fmt', s: D, r: r, from: HW.P_DET_ROW, c1: 1, c2: HW.D_V0 - 1, fs: HW.PROTO });
    for (var c = 0; c < 3 * N; c++) add({ op: 'cellFmt', s: D, r: r, c: HW.D_V0 + c, fs: HW.PROTO, fr: HW.P_DET_ROW, fc: HW.D_V0 + c % 3 });
    add({ op: 'cellFmt', s: D, r: r, c: CURC, fs: HW.PROTO, fr: HW.P_DET_ROW, fc: 4 });   // CUR 칸 서식 = UOM 칸 (구글 시트로 바꾸면 _proto 탭이 Z열(26)까지만 남음)
    set(D, r, 1, i + 1);
    set(D, r, 2, txt_(it.item));
    set(D, r, 3, txt_(it.desc || it.name || ''));
    set(D, r, 4, txt_(it.uom || ''));
    if (String(p.year == null ? '' : p.year).trim()) set(D, r, 5, num(p.year));
    if (String(p.price == null ? '' : p.price).trim()) { set(D, r, 7, num(p.price)); add({ op: 'nf', s: D, r: r, c: 7, f: curFmt_(String(p.cur || 'USD').toUpperCase()) }); }
    set(D, r, 8, lk('$C:$Q', 5));
    set(D, r, 9, '=N' + r);
    set(D, r, 10, '=IF(AND(ISNUMBER(H' + r + '), ISNUMBER(I' + r + ')), H' + r + '*I' + r + ', "")');
    set(D, r, 11, '=IFERROR(VLOOKUP($B' + r + ', ' + QR + '$E:$Q, 12, FALSE)&"", ' + fStr_(it.program || '') + ')');
    set(D, r, 12, lk('$C:$R', 16));
    set(D, r, 13, lk('$C:$Q', 15));
    set(D, r, 14, lk('$C:$Q', 7));
    set(D, r, 15, lk('$C:$Q', 8));
    set(D, r, 16, lk('$C:$M', 11, fStr_(hwNeedText_(it))));
    var cur = pk ? curOfQ(pk.q) : usedCurs[0];
    [9, 10, 14].forEach(function (c2) { add({ op: 'nf', s: D, r: r, c: c2, f: curFmt_(cur) }); });
    vendors.forEach(function (v, j) {
      var c = HW.D_V0 + 3 * j, vk = '$B' + r + '&' + A(c) + '$3';
      var up = 'VLOOKUP(' + vk + ', ' + QR + '$B:$L, 8, FALSE)';   // 견적이 빈 줄 · 줄이 없으면 No Bid
      set(D, r, c, '=IFERROR(IF(' + up + '&""="", "No Bid", ' + up + '), "No Bid")');
      set(D, r, c + 1, '=IFERROR(VLOOKUP(' + vk + ', ' + QR + '$B:$L, 9, FALSE)&"", "")');
      set(D, r, c + 2, '=IFERROR(VLOOKUP(' + vk + ', ' + QR + '$B:$R, 17, FALSE)&"", "")');
      var q = (it.quotes || {})[v];
      if (quoted(q)) add({ op: 'nf', s: D, r: r, c: c, f: curFmt_(curOfQ(q)) });
    });
    set(D, r, CURC, lk('$C:$S', 17));
    if (String(it.program || '').trim() === '') add({ op: 'bg', s: D, r: r, c: 11, color: TPL.FILL });
  });
  // 업체 추가 비용 (선택): 그 업체를 견적 종합에서 한 자재라도 선정했을 때만 금액 (시트에서 선정을 바꿔도 따라감)
  xlines.forEach(function (x, j) {
    var r = dRow(n + j), nm = nameOf[x.vendor], xn = x.names.join(' · ');
    add({ op: 'fmt', s: D, r: r, from: HW.P_DET_ROW, c1: 1, c2: HW.D_V0 - 1, fs: HW.PROTO });
    add({ op: 'cellFmt', s: D, r: r, c: CURC, fs: HW.PROTO, fr: HW.P_DET_ROW, fc: 4 });   // CUR 칸 서식 = UOM 칸 (구글 시트로 바꾸면 _proto 탭이 Z열(26)까지만 남음)
    set(D, r, 2, '추가 비용'); set(D, r, 3, txt_(xn)); set(D, r, 8, 1);
    set(D, r, 9, '=IF(COUNTIFS(' + QR + '$A:$A, TRUE, ' + QR + '$Q:$Q, ' + fStr_(nm) + ')>0, ' + x.amount + ', 0)');   // 그 업체를 한 자재라도 체크(선정)했을 때
    set(D, r, 10, '=IF(AND(ISNUMBER(H' + r + '), ISNUMBER(I' + r + ')), H' + r + '*I' + r + ', "")');
    set(D, r, 12, '추가 비용'); set(D, r, 13, txt_(nm)); set(D, r, 14, '=I' + r); set(D, r, CURC, x.cur);
    [9, 10, 14].forEach(function (c2) { add({ op: 'nf', s: D, r: r, c: c2, f: curFmt_(x.cur) }); });
  });
  var dLast = dRow(n + xlines.length - 1), curL = A(CURC);
  if (n + xlines.length) add({ op: 'border', s: D, r1: HW.D_FIRST, c1: 1, r2: dLast, c2: CURC });
  // 통화별 합계 (USD 등) + 원화 합계 (적용 환율은 숫자로, 기준일 표시)
  var tr = dLast + 2, totRow = {};
  usedCurs.filter(function (c) { return c !== 'KRW' || usedCurs.length === 1; }).forEach(function (c, k) {
    var r = tr + k; totRow[c] = r;
    add({ op: 'fmt', s: D, r: r, from: HW.P_DET_CUR, c1: 1, c2: HW.D_V0 - 1, fs: HW.PROTO });
    set(D, r, 9, c);
    set(D, r, 10, '=SUMIF($' + curL + '$' + HW.D_FIRST + ':$' + curL + '$' + dLast + ', "' + c + '", $J$' + HW.D_FIRST + ':$J$' + dLast + ')');
    add({ op: 'nf', s: D, r: r, c: 10, f: curFmt_(c) });
  });
  var kr = tr + Object.keys(totRow).length, md = (base.getMonth() + 1) + '/' + base.getDate();
  if (!(usedCurs.length === 1 && usedCurs[0] === 'KRW')) {
    add({ op: 'fmt', s: D, r: kr, from: HW.P_DET_KRW, c1: 1, c2: HW.D_V0 - 1, fs: HW.PROTO });
    set(D, kr, 8, md + '일 기준'); set(D, kr, 9, 'KRW');
    set(D, kr, 10, '=' + usedCurs.map(function (c) {
      return c === 'KRW' ? 'SUMIF($' + curL + '$' + HW.D_FIRST + ':$' + curL + '$' + dLast + ', "KRW", $J$' + HW.D_FIRST + ':$J$' + dLast + ')' : 'J' + totRow[c] + '*' + Number(rates[c]);
    }).join('+'));
    add({ op: 'nf', s: D, r: kr, c: 10, f: curFmt_('KRW') });
  }
  if (n) {
    add({ op: 'listRange', s: D, r1: HW.D_FIRST, r2: dRow(n - 1), c: 6, ref: "'" + HW.DATA + "'!$C$1:$C$18" });
    add({ op: 'listRange', s: D, r1: HW.D_FIRST, r2: dRow(n - 1), c: 12, ref: "'" + HW.DATA + "'!$B$1:$B$7" });
  }

  /* ---------- 구매요약: 업체마다 두 줄 (선정한 업체 · 아직 선정이 없으면 견적 낸 업체) ---------- */
  var sv = vendors.filter(function (v) { return pick.some(function (pk) { return pk && pk.v === v; }); });
  if (!sv.length) sv = vendors.filter(function (v) { return items.some(function (it) { return quoted((it.quotes || {})[v]); }); });
  items.forEach(function (it, i) { if (it.fixed && sv.indexOf(it.fixed.vendor) < 0) sv.push(it.fixed.vendor); });
  var DR = "'" + D + "'!", multi = usedCurs.length > 1;
  sv.forEach(function (v, k) {
    var r = HW.S_FIRST + 2 * k, nm = nameOf[v] || v, xv = XC[v] || {};
    var mine = items.map(function (it, i) { return pick[i] && pick[i].v === v ? it : null; }).filter(Boolean);
    var top = function (f) { var cnt = {}, best = '', bn = 0; mine.forEach(function (it) { var x = String(f(it) || '').trim(); if (!x) return; cnt[x] = (cnt[x] || 0) + 1; if (cnt[x] > bn) { bn = cnt[x]; best = x; } }); return best; };
    var reason = (function () { var rs = {}; mine.forEach(function (it) { var x = reasonOf(it, items.indexOf(it)); if (x) rs[x] = (rs[x] || 0) + 1; }); return Object.keys(rs).sort(function (a, b) { return rs[b] - rs[a]; })[0] || ''; })();
    var vcur = (function () { var q = mine.length ? pick[items.indexOf(mine[0])].q : null; return q ? curOfQ(q) : usedCurs[0]; })();
    add({ op: 'fmt', s: S, r: r, from: HW.P_SUM1, c1: 1, c2: 12, fs: HW.PROTO });
    add({ op: 'fmt', s: S, r: r + 1, from: HW.P_SUM2, c1: 1, c2: 12, fs: HW.PROTO });
    add({ op: 'height', s: S, r: r, pt: 19.5 }); add({ op: 'height', s: S, r: r + 1, pt: 19.5 });
    set(S, r, 2, k + 1);
    set(S, r, 3, txt_(nm));
    set(S, r + 1, 3, '(공급사' + (String(xv.country || '').trim() ? ', ' + String(xv.country).trim() : '') + ')');
    set(S, r, 4, txt_(top(function (it) { return String(it.desc || it.name || '').split(/[,(]/)[0]; })));
    set(S, r, 5, txt_(top(function (it) { return it.uom; })));
    set(S, r, 6, '=COUNTIFS(' + DR + '$M:$M, $C' + r + ', ' + DR + '$B:$B, "<>추가 비용")');   // 품목수 · 구매량에 추가 비용 줄은 세지 않음 (금액에는 들어감)
    set(S, r, 7, '=SUMIFS(' + DR + '$H:$H, ' + DR + '$M:$M, $C' + r + ', ' + DR + '$B:$B, "<>추가 비용")');
    // 구매금액: 통화가 하나면 그 업체 합가 모두, 여럿이면 그 업체 통화 줄만 (다른 통화 추가 비용은 아래 통화별 합계에)
    set(S, r, 8, multi ? '=SUMIFS(' + DR + '$J:$J, ' + DR + '$M:$M, $C' + r + ', ' + DR + '$' + curL + ':$' + curL + ', "' + vcur + '")' : '=SUMIF(' + DR + '$M:$M, $C' + r + ', ' + DR + '$J:$J)');
    add({ op: 'nf', s: S, r: r, c: 8, f: curFmt_(vcur) });
    if (String(xv.inc || '').trim()) set(S, r, 9, String(xv.inc).trim());
    else add({ op: 'bg', s: S, r: r, c: 9, color: TPL.FILL });
    if (reason) set(S, r, 10, txt_(reason));
    if (multi) set(S, r, 11, vcur);   // 통화가 여럿이면 K열 CUR 로 통화별 합계
    [2, 4, 5, 6, 7, 8, 9, 10].concat(multi ? [11] : []).forEach(function (c) { add({ op: 'merge', s: S, r1: r, c1: c, r2: r + 1, c2: c }); });
  });
  var sEnd = HW.S_FIRST + 2 * sv.length - 1, sr = sEnd + 1;
  if (multi) set(S, 3, 11, 'CUR');
  var sumCurs = multi ? usedCurs : usedCurs.slice(0, 1), sTot = {};
  sumCurs.forEach(function (c, k) {
    var r = sr + k; sTot[c] = r;
    add({ op: 'fmt', s: S, r: r, from: HW.P_SUM_TOTAL, c1: 1, c2: 12, fs: HW.PROTO });
    add({ op: 'height', s: S, r: r, pt: 26.25 });
    set(S, r, 2, multi ? '합  계 (' + c + ')' : '합  계');
    add({ op: 'merge', s: S, r1: r, c1: 2, r2: r, c2: 5 });
    var rg = function (col) { return col + HW.S_FIRST + ':' + col + Math.max(HW.S_FIRST, sEnd); };
    set(S, r, 6, multi ? '=SUMIF(' + rg('K') + ', "' + c + '", ' + rg('F') + ')' : '=SUM(' + rg('F') + ')');
    set(S, r, 7, multi ? '=SUMIF(' + rg('K') + ', "' + c + '", ' + rg('G') + ')' : '=SUM(' + rg('G') + ')');
    set(S, r, 8, multi ? '=SUMIF(' + DR + '$' + curL + ':$' + curL + ', "' + c + '", ' + DR + '$J:$J)' : '=SUM(' + rg('H') + ')');   // 통화별 금액은 구매내역서 CUR 열로 (추가 비용 포함)
    add({ op: 'nf', s: S, r: r, c: 8, f: curFmt_(c) });
    add({ op: 'merge', s: S, r1: r, c1: 8, r2: r, c2: 10 });
  });
  var sk = sr + sumCurs.length, fxc = usedCurs.filter(function (c) { return c !== 'KRW'; });
  if (fxc.length || multi) {
    add({ op: 'fmt', s: S, r: sk, from: HW.P_SUM_KRW, c1: 1, c2: 12, fs: HW.PROTO });
    add({ op: 'height', s: S, r: sk, pt: 26.25 });
    set(S, sk, 2, '원화 합계');
    add({ op: 'merge', s: S, r1: sk, c1: 2, r2: sk, c2: 7 });
    set(S, sk, 8, '=' + sumCurs.map(function (c) { return 'H' + sTot[c] + (c === 'KRW' ? '' : '*' + Number(rates[c])); }).join('+'));
    add({ op: 'nf', s: S, r: sk, c: 8, f: curFmt_('KRW') });
    set(S, sk, 10, '※적용환율(' + md + ') : \n' + fxc.map(function (c) { return qtyText_(Number(rates[c])) + '원/' + c; }).join(', '));
  }

  /* ---------- 구매일정계획 · 사업부담당확인 ---------- */
  return ops.concat(scheduleConfirmOps_(base, schedule, extra, { sheet: HW.SCHEDULE, yr: 2, mr: 3, r0: 4, lt: 4, c0: 5, fa: 5, fb: 6, minCols: 28, allFmt: true, confirm: HW.CONFIRM, confirmHead: '품의 제목' }));
}
