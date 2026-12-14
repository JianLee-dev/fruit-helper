/* converter.js — 올본·든든 발주 파일 → 허브메카 업로드 양식 변환 로직
 * DOM 에 의존하지 않는 순수 로직만 담는다. 브라우저에서는 window.FOH, Node 에서는 module.exports.
 */
(function (root, factory) {
  var api = factory();
  if (typeof module === 'object' && module.exports) module.exports = api;
  else root.FOH = api;
})(typeof globalThis !== 'undefined' ? globalThis : this, function () {
  'use strict';

  // 업로드 양식(전산업로드양식(비고)) 헤더 A~N
  var UPLOAD_HEADERS = [
    'NO', '식품명/상세식품명', '식품설명', '단위',
    '월', '화', '수', '목', '금', '토', '일',
    '총 량', '거래처학교', '비고'
  ];
  var DAY_NAMES = ['월', '화', '수', '목', '금', '토', '일'];

  // 원본 파일 종류별 열 정의: [헤더명 또는 헤더명 배열, 헤더가 없을 때 쓰는 열 번호(0부터)]
  var SPECS = {
    allbon: {
      key: 'allbon',
      label: '올본',
      cols: {
        coord: ['좌표', 46],        // AU
        vendor: ['발주업체', 47],    // AV
        vendorSub: ['배송업체', 48], // AW
        name: ['상품명', 6],        // G
        kg: ['발주량', 8],          // I
        date: ['납품예정일자', 26],  // AA
        preIn: [['선입고일자', '선입고날짜'], 27], // AB (급식선입 날짜)
        note: ['비고', 41]          // AP
      },
      detect: function (set) {
        return has(set, '좌표') && (has(set, '상품명') || has(set, '발주량'));
      }
    },
    deundeun: {
      key: 'deundeun',
      label: '든든',
      cols: {
        coord: ['롤테이너', 4],       // E
        date: ['납품예정일', 5],      // F
        vendor: ['*시설명', 8],      // I
        vendorSub: ['납품업체', 3],   // D
        name: ['식품설명', 18],       // S
        kg: ['주문중량', 23],         // X
        kgAlt: ['수량', 22]           // W (주문중량이 없을 때)
      },
      detect: function (set) {
        return has(set, '롤테이너') && (has(set, '식품설명') || has(set, '*시설명'));
      }
    }
  };

  function has(set, k) { return Object.prototype.hasOwnProperty.call(set, k); }

  // 헤더 비교용 정규화: BOM·줄바꿈·공백 제거
  function norm(v) {
    return String(v == null ? '' : v)
      .replace(/[\uFEFF\u00A0]/g, ' ')
      .replace(/\s+/g, '')
      .trim();
  }
  function cellText(v) {
    if (v == null) return '';
    return String(v).trim();
  }

  /* ── 시트 종류 판별 ──────────────────────────────────────── */
  function detectSheet(aoa) {
    var limit = Math.min(aoa.length, 25);
    for (var r = 0; r < limit; r++) {
      var row = aoa[r] || [], set = {}, c;
      for (c = 0; c < row.length; c++) {
        var n = norm(row[c]);
        if (n) set[n] = c;
      }
      var keys = Object.keys(SPECS);
      for (var i = 0; i < keys.length; i++) {
        if (SPECS[keys[i]].detect(set)) {
          return { kind: keys[i], headerRow: r, headerSet: set };
        }
      }
    }
    return null;
  }

  function resolveCols(spec, set) {
    var out = {};
    for (var k in spec.cols) {
      if (!Object.prototype.hasOwnProperty.call(spec.cols, k)) continue;
      var pair = spec.cols[k];
      var names = Array.isArray(pair[0]) ? pair[0] : [pair[0]];
      var found = null;
      for (var j = 0; j < names.length && found == null; j++) {
        var name = norm(names[j]);
        if (has(set, name)) found = set[name];
      }
      out[k] = found == null ? pair[1] : found;
    }
    return out;
  }

  /* ── 날짜 ─────────────────────────────────────────────────− */
  function okDate(y, m, d) {
    if (!(y > 1900 && y < 3000) || !(m >= 1 && m <= 12) || !(d >= 1 && d <= 31)) return null;
    return { y: y, m: m, d: d };
  }

  function fromNumber(n) {
    if (!isFinite(n)) return null;
    // 20261221 같은 YYYYMMDD 숫자
    if (Number.isInteger(n) && n >= 19000101 && n <= 29991231) {
      return okDate(Math.floor(n / 10000), Math.floor(n / 100) % 100, n % 100);
    }
    // 엑셀 일련번호 (1900 체계)
    if (n > 20000 && n < 90000) {
      var dt = new Date(Math.round((n - 25569) * 86400000));
      return okDate(dt.getUTCFullYear(), dt.getUTCMonth() + 1, dt.getUTCDate());
    }
    return null;
  }

  function parseDate(v) {
    if (v == null || v === '') return null;
    if (v instanceof Date) {
      if (isNaN(v.getTime())) return null;
      return okDate(v.getFullYear(), v.getMonth() + 1, v.getDate());
    }
    if (typeof v === 'number') return fromNumber(v);
    var s = String(v).trim();
    var m = s.match(/^(\d{4})\s*[.\-\/년]\s*(\d{1,2})\s*[.\-\/월]\s*(\d{1,2})/);
    if (m) return okDate(+m[1], +m[2], +m[3]);
    m = s.match(/^(\d{4})(\d{2})(\d{2})$/);
    if (m) return okDate(+m[1], +m[2], +m[3]);
    return null;
  }

  // 월요일 = 0 … 일요일 = 6
  function weekdayOf(date) {
    if (!date) return -1;
    var dow = new Date(Date.UTC(date.y, date.m - 1, date.d)).getUTCDay(); // 0=일
    return (dow + 6) % 7;
  }

  function isoOf(date) {
    if (!date) return '';
    var p = function (n) { return n < 10 ? '0' + n : '' + n; };
    return date.y + '-' + p(date.m) + '-' + p(date.d);
  }

  /* ── 수량 ─────────────────────────────────────────────────− */
  // 상품명에서 '~g' 중량을 찾는다. '1kg' 의 g 는 절대 잡지 않는다.
  function gramsInName(name) {
    var s = String(name == null ? '' : name);
    var m = s.match(/(\d[\d,]*(?:\.\d+)?)\s*[gG](?![A-Za-z])/);
    if (!m) return null;
    var g = parseFloat(m[1].replace(/,/g, ''));
    return isFinite(g) && g > 0 ? g : null;
  }

  function toNumber(v) {
    if (v == null || v === '') return null;
    if (typeof v === 'number') return isFinite(v) ? v : null;
    var s = String(v).replace(/[,\s]/g, '');
    if (!s) return null;
    var n = Number(s);
    return isFinite(n) ? n : null;
  }

  function quantityFor(kg, grams) {
    if (kg == null) return null;
    if (grams) return Math.round((kg * 1000) / grams); // 개수
    return Math.round(kg * 10) / 10;                   // kg 소수 첫째자리
  }

  /* ── 정렬 ─────────────────────────────────────────────────− */
  function chunks(s) {
    return String(s == null ? '' : s).match(/(\d+(?:\.\d+)?|\D+)/g) || [];
  }
  // 좌표·롤테이너 자연 정렬 ('가락 : 9-01' 이 '가락 : 11-11' 보다 앞)
  function naturalCompare(a, b) {
    var x = chunks(a), y = chunks(b), n = Math.min(x.length, y.length);
    for (var i = 0; i < n; i++) {
      var p = x[i], q = y[i];
      var pn = /^\d/.test(p), qn = /^\d/.test(q);
      if (pn && qn) {
        var d = parseFloat(p) - parseFloat(q);
        if (d) return d < 0 ? -1 : 1;
      } else if (p !== q) {
        return p < q ? -1 : 1;
      }
    }
    return x.length - y.length;
  }

  // 좌표 정렬: '창고/층' 부분을 먼저, 그다음 '선반-칸' 숫자를 자연 순서로.
  // 예) 가락 : 08-02 → 가락 : 29-01 → 가락2층 : 35-10
  function splitCoord(v) {
    var s = String(v == null ? '' : v).trim();
    var i = s.indexOf(':');
    if (i < 0) return { loc: s, pos: '' };
    return { loc: s.slice(0, i).trim(), pos: s.slice(i + 1).trim() };
  }

  function compareCoord(a, b) {
    var A = splitCoord(a), B = splitCoord(b);
    var c = naturalCompare(A.loc, B.loc);
    return c !== 0 ? c : naturalCompare(A.pos, B.pos);
  }

  /* ── 원본 시트 파싱 ─────────────────────────────────────── */
  function parseSheet(aoa, fileName) {
    var det = detectSheet(aoa);
    if (!det) {
      return {
        fileName: fileName, kind: null, sheetRow: 0, orders: [], cols: null,
        warnings: [{ level: 'error', file: fileName, message: '올본/든든 헤더를 찾지 못했습니다' }]
      };
    }
    var spec = SPECS[det.kind];
    var cols = resolveCols(spec, det.headerSet);
    var orders = [], warnings = [];

    for (var r = det.headerRow + 1; r < aoa.length; r++) {
      var row = aoa[r] || [];
      var coord = cellText(row[cols.coord]);
      var name = cellText(row[cols.name]);
      if (!coord && !name) continue;

      var kg = toNumber(row[cols.kg]);
      if (kg == null && cols.kgAlt != null) kg = toNumber(row[cols.kgAlt]);
      var date = parseDate(row[cols.date]);
      var vendor = cellText(row[cols.vendor]);
      var vendorSub = cellText(row[cols.vendorSub]);
      var note = spec.key === 'allbon' ? cellText(row[cols.note]) : '';

      // 올본 AB열(선입고일자)에 날짜가 있으면 그 날짜(급식선입) 기준으로 요일 칸을 채우고,
      // 비고 맨 앞에 '{납품예정일}일급식선입' / 납품예정일이 없으면 '급식선입' 을 붙인다.
      var preDate = null, preInRaw = null;
      if (cols.preIn != null) {
        preInRaw = row[cols.preIn];
        preDate = parseDate(preInRaw);
      }
      var noteOriginal = note;
      if (preDate) {
        var mark = date ? date.d + '일급식선입' : '급식선입';
        note = noteOriginal ? mark + '/' + noteOriginal : mark;
        if (!date) {
          warnings.push({
            level: 'warn', file: fileName, row: r + 1, coord: coord, name: name,
            message: '납품예정일자가 비어 있고 선입고날짜만 있어 비고를 "' + mark + '" 로 처리'
          });
        }
      } else if (cellText(preInRaw)) {
        warnings.push({
          level: 'warn', file: fileName, row: r + 1, coord: coord, name: name,
          message: '선입고날짜를 날짜로 읽지 못해 납품예정일 기준으로 처리'
        });
      }
      var effectiveDate = preDate || date;

      var compact = coord.replace(/\s+/g, '');
      var dest = null;
      if (compact.indexOf('가락') === 0) dest = 'garak';
      else if (compact.indexOf('강서') === 0) dest = 'gangseo';

      if (!dest) {
        warnings.push({
          level: 'warn', file: fileName, row: r + 1, coord: coord, name: name,
          message: '좌표가 가락/강서로 시작하지 않아 제외'
        });
      }
      if (!effectiveDate) {
        warnings.push({
          level: 'warn', file: fileName, row: r + 1, coord: coord, name: name,
          message: '납품예정일을 읽지 못해 요일 칸을 비움'
        });
      }
      if (kg == null) {
        warnings.push({
          level: 'warn', file: fileName, row: r + 1, coord: coord, name: name,
          message: '발주량이 비어 있음'
        });
      }

      orders.push({
        file: fileName, row: r + 1, kind: spec.key,
        name: name, kg: kg, grams: gramsInName(name),
        date: effectiveDate, deliveryDate: date, preDate: preDate,
        coord: coord, vendor: vendor, vendorSub: vendorSub,
        note: note, noteOriginal: noteOriginal, dest: dest
      });
    }

    return {
      fileName: fileName, kind: det.kind, sheetRow: det.headerRow + 1,
      cols: cols, orders: orders, warnings: warnings
    };
  }

  /* ── 업로드 양식 행 만들기 ──────────────────────────────── */
  function buildUploadRows(orders) {
    var rows = [];
    for (var i = 0; i < orders.length; i++) {
      var o = orders[i];
      var qty = quantityFor(o.kg, o.grams);
      var day = o.date ? weekdayOf(o.date) : -1;
      var cells = [i + 1, o.name, null, null];
      for (var d = 0; d < 7; d++) cells.push(d === day ? qty : null);
      cells.push(null);                                  // 총 량
      var vendor = o.vendor || '';
      // 거래처학교는 닫는 괄호 없이 '학교명[거래처명' 형태로 적는다.
      if (o.vendorSub) vendor = vendor + '[' + o.vendorSub;
      cells.push(vendor);                                // 거래처학교
      cells.push(o.note ? o.note : null);                // 비고
      rows.push({ no: i + 1, cells: cells, order: o, qty: qty, day: day });
    }
    return rows;
  }

  /* ── 전체 변환 ──────────────────────────────────────────── */
  function convertAll(batches) {
    var pool = { garak: [], gangseo: [] };
    var warnings = [];
    (batches || []).forEach(function (b) {
      (b.warnings || []).forEach(function (w) { warnings.push(w); });
      (b.orders || []).forEach(function (o) { if (o.dest) pool[o.dest].push(o); });
    });

    var out = { garak: null, gangseo: null, warnings: warnings };
    ['garak', 'gangseo'].forEach(function (k) {
      var arr = pool[k].slice();
      arr.sort(function (a, b) { return compareCoord(a.coord, b.coord); });
      var cols = UPLOAD_HEADERS.slice();
      var rows = buildUploadRows(arr);
      out[k] = {
        dest: k, orders: arr, rows: rows, header: cols,
        dates: arr.map(function (o) { return o.date; }).filter(Boolean)
      };
    });
    return out;
  }

  function dateRange(dates) {
    if (!dates || !dates.length) return null;
    var sorted = dates.slice().sort(function (a, b) {
      return (a.y - b.y) || (a.m - b.m) || (a.d - b.d);
    });
    return { from: sorted[0], to: sorted[sorted.length - 1] };
  }

  return {
    UPLOAD_HEADERS: UPLOAD_HEADERS,
    DAY_NAMES: DAY_NAMES,
    SPECS: SPECS,
    detectSheet: detectSheet,
    resolveCols: resolveCols,
    parseDate: parseDate,
    weekdayOf: weekdayOf,
    isoOf: isoOf,
    gramsInName: gramsInName,
    quantityFor: quantityFor,
    toNumber: toNumber,
    naturalCompare: naturalCompare,
    compareCoord: compareCoord,
    splitCoord: splitCoord,
    parseSheet: parseSheet,
    buildUploadRows: buildUploadRows,
    convertAll: convertAll,
    dateRange: dateRange
  };
});
