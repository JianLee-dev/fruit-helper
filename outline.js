/* outline.js — 2단계 '생산개요 제작' 순수 로직
 *  · 발주서(싱싱플러스/바르미) 읽기 → 상품명 자동 매칭 → 생산개요 채울 칸 계산
 *  · 원본 생산개요.xlsx 의 sheet1.xml 을 직접 패치해 수식·서식 보존 (JSZip 필요 없음: 문자열 처리)
 *  · 요약본(A~R열, 수식 → 값, 0행 제거) 생성
 * 브라우저에서는 window.FOOutline, Node 에서는 module.exports.
 */
(function (root, factory) {
  var api = factory();
  if (typeof module === 'object' && module.exports) module.exports = api;
  else root.FOOutline = api;
})(typeof globalThis !== 'undefined' ? globalThis : this, function () {
  'use strict';

  /* ══ 공통 유틸 ═══════════════════════════════════════════ */
  function colToNum(c) { var n = 0, i; for (i = 0; i < c.length; i++) n = n * 26 + (c.charCodeAt(i) - 64); return n; }
  function numToCol(n) { var s = '', r; while (n > 0) { r = (n - 1) % 26; s = String.fromCharCode(65 + r) + s; n = (n - r - 1) / 26; } return s; }
  function splitRef(ref) {
    var m = /^\$?([A-Za-z]{1,3})\$?(\d+)$/.exec(String(ref || '').trim());
    return m ? { col: m[1].toUpperCase(), row: parseInt(m[2], 10), c: colToNum(m[1].toUpperCase()) } : null;
  }
  function pad2(n) { return n < 10 ? '0' + n : '' + n; }
  function decodeXml(s) {
    return String(s).replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&amp;/g, '&');
  }
  function encodeXml(s) {
    return String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
  }
  function parseAttrs(s) {
    var out = {}, re = /([A-Za-z_:][-A-Za-z0-9_:.]*)\s*=\s*"([^"]*)"/g, m;
    while ((m = re.exec(s || ''))) out[m[1]] = m[2];
    return out;
  }
  function fmtNum(n) {
    if (typeof n !== 'number' || !isFinite(n)) return '0';
    if (n === 0) return '0';
    var a = Math.abs(n);
    if (a >= 1e-9 && a < 1e15) return String(n);
    return n.toExponential(12).replace(/e([+-])(\d)$/, 'e$10$2');
  }
  function toNum(v) {
    if (typeof v === 'number') return v;
    if (v === null || v === undefined || v === '') return 0;
    if (typeof v === 'string') {
      var t = v.replace(/,/g, '').trim();
      if (/^-?\d+(\.\d+)?$/.test(t)) return parseFloat(t);
    }
    return 0;
  }

  /* ══ 엑셀 XML 읽기 ═══════════════════════════════════════ */
  function sheetPrefix(xml) {
    var m = /<([A-Za-z0-9]+):worksheet\b/.exec(xml);
    return m ? m[1] + ':' : '';
  }

  function parseSharedStrings(xml) {
    var out = [];
    if (!xml) return out;
    var re = /<(?:[A-Za-z0-9]+:)?si\b[^>]*>([\s\S]*?)<\/(?:[A-Za-z0-9]+:)?si>/g, m;
    while ((m = re.exec(xml))) {
      var body = m[1], text = '', tre = /<(?:[A-Za-z0-9]+:)?t\b[^>]*>([\s\S]*?)<\/(?:[A-Za-z0-9]+:)?t>/g, t;
      while ((t = tre.exec(body))) text += decodeXml(t[1]);
      out.push(text);
    }
    return out;
  }

  /* sheet1.xml → { prefix, cells:{ref:{attrs,t,f,v,is}}, rows:[{r,attrs,xml,cellRefs}], merges:[..] } */
  function parseSheet(xml) {
    var p = sheetPrefix(xml);
    var cells = {}, rows = [];
    var rowRe = new RegExp('<' + p + 'row\\b([^>]*?)(?:/>|>([\\s\\S]*?)</' + p + 'row>)', 'g');
    var cellRe = new RegExp('<' + p + 'c\\b([^>]*?)(?:/>|>([\\s\\S]*?)</' + p + 'c>)', 'g');
    var fRe = new RegExp('<' + p + 'f\\b([^>]*?)(?:/>|>([\\s\\S]*?)</' + p + 'f>)');
    var vRe = new RegExp('<' + p + 'v\\b[^>]*>([\\s\\S]*?)</' + p + 'v>');
    var isRe = new RegExp('<' + p + 'is\\b[^>]*>([\\s\\S]*?)</' + p + 'is>');
    var m;
    while ((m = rowRe.exec(xml))) {
      var rowAttrs = parseAttrs(m[1]), body = m[2] || '';
      var row = { r: parseInt(rowAttrs.r, 10), attrs: rowAttrs, xml: m[0], cells: [], start: m.index, end: rowRe.lastIndex };
      var cm;
      cellRe.lastIndex = 0;
      while ((cm = cellRe.exec(body))) {
        var a = parseAttrs(cm[1]), inner = cm[2] || '';
        var ref = a.r, info = { ref: ref, col: a.c, attrs: a, t: a.t || 'n', f: null, v: null, is: null, xml: cm[0], body: inner };
        var fm = fRe.exec(inner);
        if (fm) {
          var fa = parseAttrs(fm[1]);
          info.f = { text: fm[2] === undefined ? '' : decodeXml(fm[2]), t: fa.t || '', si: fa.si || '', ref: fa.ref || '', xml: fm[0] };
        }
        var vm = vRe.exec(inner);
        if (vm) info.v = decodeXml(vm[1]);
        var im = isRe.exec(inner);
        if (im) {
          var tTxt = '', tre = new RegExp('<' + p + 't\\b[^>]*>([\\s\\S]*?)</' + p + 't>', 'g'), tm;
          while ((tm = tre.exec(im[1]))) tTxt += decodeXml(tm[1]);
          info.is = tTxt;
        }
        cells[ref] = info;
        row.cells.push(ref);
      }
      rows.push(row);
    }
    var merges = [], mm, mRe = new RegExp('<' + p + 'mergeCell\\b[^>]*?ref="([^"]+)"', 'g');
    while ((mm = mRe.exec(xml))) merges.push(mm[1]);
    return { prefix: p, cells: cells, rows: rows, merges: merges, xml: xml };
  }

  function cellText(cell, sst) {
    if (!cell) return '';
    if (cell.t === 's') return sst[parseInt(cell.v, 10)] || '';
    if (cell.t === 'inlineStr') return cell.is || cell.v || '';
    if (cell.t === 'str') return cell.v == null ? '' : cell.v;
    return cell.v == null ? '' : cell.v;
  }
  function cellNumber(cell, sst) {
    if (!cell) return 0;
    if (cell.t === 's' || cell.t === 'inlineStr') return toNum(cellText(cell, sst));
    return cell.v == null || cell.v === '' ? 0 : parseFloat(cell.v) || 0;
  }

  /* ══ 수식 계산기 (SUM + 사칙연산) ════════════════════════
   * 시트의 모든 수식을 실제 값으로 평가한다. (요약본 생성 · 검증용)
   */
  function buildFormulaMap(sheet) {
    var byRef = {}, shared = {}, i, ref, c;
    for (ref in sheet.cells) {
      c = sheet.cells[ref];
      if (!c.f) continue;
      if (c.f.t === 'shared' && c.f.si) {
        if (c.f.text) shared[c.f.si] = { ref: ref, text: c.f.text };
        byRef[ref] = { text: c.f.text, sharedSi: c.f.si, isMaster: !!c.f.text };
      } else {
        byRef[ref] = { text: c.f.text, sharedSi: '', isMaster: true };
      }
    }
    for (ref in byRef) {
      var f = byRef[ref];
      if (f.sharedSi && !f.isMaster && shared[f.sharedSi]) {
        var master = shared[f.sharedSi];
        var a = splitRef(master.ref), b = splitRef(ref);
        f.text = shiftFormula(master.text, b.c - a.c, b.row - a.row);
      }
      if (f.text === '' ) f.text = '0';
    }
    return byRef;
  }

  function shiftFormula(text, dx, dy) {
    return String(text).replace(/(\$?)([A-Z]{1,3})(\$?)(\d{1,7})/g, function (all, d1, col, d2, row) {
      var c = colToNum(col), r = parseInt(row, 10);
      if (!d1) c += dx;
      if (!d2) r += dy;
      if (c < 1 || r < 1) return all;
      return (d1 ? '$' : '') + numToCol(c) + (d2 ? '$' : '') + r;
    });
  }

  function tokenizeFormula(src) {
    var s = String(src).replace(/^=/, '').replace(/\s+/g, ''), i = 0, out = [];
    while (i < s.length) {
      var ch = s[i];
      if (/[0-9.]/.test(ch)) {
        var j = i;
        while (j < s.length && /[0-9.]/.test(s[j])) j++;
        out.push({ t: 'num', v: parseFloat(s.slice(i, j)) }); i = j;
      } else if (/[A-Za-z$]/.test(ch)) {
        var k = i;
        while (k < s.length && /[A-Za-z$]/.test(s[k])) k++;
        var word = s.slice(i, k);
        if (s[k] === '(') { out.push({ t: 'fn', v: word.toUpperCase() }); i = k; continue; }
        while (k < s.length && /[0-9$]/.test(s[k])) k++;
        var ref = s.slice(i, k).replace(/\$/g, '');
        i = k;
        if (s[i] === ':') {
          i++;
          var k2 = i;
          while (k2 < s.length && /[A-Za-z$0-9]/.test(s[k2])) k2++;
          out.push({ t: 'range', v: ref + ':' + s.slice(i, k2).replace(/\$/g, '') });
          i = k2;
        } else {
          out.push({ t: 'ref', v: ref });
        }
      } else if ('+-*/()'.indexOf(ch) >= 0) { out.push({ t: ch }); i++; }
      else if (ch === ',') { out.push({ t: ',' }); i++; }
      else { i++; }
    }
    return out;
  }

  /* 수식 하나를 평가. ctx.get(ref) / ctx.sumRange(a,b) */
  function evalFormula(src, ctx) {
    var toks = tokenizeFormula(src), pos = 0;
    function peek() { return toks[pos]; }
    function eat(t) { if (toks[pos] && toks[pos].t === t) { pos++; return true; } return false; }

    function primary() {
      var tk = toks[pos++];
      if (!tk) return 0;
      if (tk.t === 'num') return tk.v;
      if (tk.t === 'ref') return ctx.get(tk.v);
      if (tk.t === '-') return -toNum(primary());
      if (tk.t === '+') return primary();
      if (tk.t === '(') { var v = expr(); eat(')'); return v; }
      if (tk.t === 'fn') {
        eat('(');
        var args = [];
        if (!peek() || peek().t !== ')') {
          for (;;) {
            if (peek() && (peek().t === 'range' || peek().t === 'ref') && toks[pos + 1] && toks[pos + 1].t === ',' ||
                (peek() && peek().t === 'range' || peek() && peek().t === 'ref')) {
              /* 인수 하나 = 셀/범위/식 */
            }
            args.push(expr());
            if (!eat(',')) break;
          }
        }
        eat(')');
        if (tk.v === 'SUM') {
          var total = 0;
          for (var i = 0; i < args.length; i++) total += toNum(args[i]);
          return total;
        }
        return 0;
      }
      if (tk.t === 'range') {
        var rr = tk.v.split(':');
        return ctx.sumRange(rr[0], rr[1]);
      }
      return 0;
    }
    function term() {
      var v = primary();
      for (;;) {
        if (eat('*')) v = toNum(v) * toNum(primary());
        else if (eat('/')) { var d = toNum(primary()); v = d === 0 ? 0 : toNum(v) / d; }
        else return v;
      }
    }
    function expr() {
      var v = term();
      for (;;) {
        if (eat('+')) { var r = term(); v = (typeof v === 'string' || typeof r === 'string') ? String(v) + String(r) : toNum(v) + toNum(r); }
        else if (eat('-')) v = toNum(v) - toNum(term());
        else return v;
      }
    }
    /* 'range' 토큰을 SUM 인수로 그대로 쓰기 위한 처리: expr → term → primary 가 range 를 sumRange 로 평가 */
    try { return expr(); } catch (e) { return 0; }
  }

  function evaluateSheet(sheet, sst) {
    var formulas = buildFormulaMap(sheet), cache = {}, visiting = {};
    function get(ref) {
      ref = String(ref).toUpperCase();
      if (ref in cache) return cache[ref];
      var cell = sheet.cells[ref];
      if (!cell) return 0;
      if (cell.f) {
        if (visiting[ref]) return 0;
        visiting[ref] = 1;
        var f = formulas[ref];
        var v = evalFormula(f ? f.text : '0', ctx);
        delete visiting[ref];
        cache[ref] = v;
        return v;
      }
      var v2 = cell.t === 'n' || cell.t === 'b' ? cellNumber(cell, sst) : cellText(cell, sst);
      cache[ref] = v2;
      return v2;
    }
    var ctx = {
      get: function (ref) { return get(ref); },
      sumRange: function (a, b) {
        var A = splitRef(a), B = splitRef(b), total = 0, r, c;
        if (!A || !B) return 0;
        for (c = Math.min(A.c, B.c); c <= Math.max(A.c, B.c); c++) {
          for (r = Math.min(A.row, B.row); r <= Math.max(A.row, B.row); r++) {
            var cell = sheet.cells[numToCol(c) + r];
            if (!cell) continue;
            var v = get(numToCol(c) + r);
            if (typeof v === 'number') total += v;
            else if (typeof v === 'string' && /^-?\d+(\.\d+)?$/.test(v.trim())) total += parseFloat(v);
          }
        }
        return total;
      }
    };
    return {
      get: get,
      value: function (ref) { return get(ref); },
      formulas: formulas
    };
  }

  /* ══ 발주서(싱싱플러스 / 바르미) 읽기 ════════════════════ */
  var DAYS = ['월', '화', '수', '목', '금'];
  var DAY_IX = { '월': 0, '화': 1, '수': 2, '목': 3, '금': 4, '토': 5, '일': 6 };

  function s(v) { return v == null ? '' : String(v).trim(); }

  function leadingNumber(v) {
    if (typeof v === 'number') return v;
    var t = s(v).replace(/,/g, '');
    var m = /^(-?\d+(?:\.\d+)?)/.exec(t);
    return m ? parseFloat(m[1]) : 0;
  }

  function excelDate(v) {
    if (v instanceof Date && !isNaN(v)) return new Date(v.getFullYear(), v.getMonth(), v.getDate());
    if (typeof v === 'number' && v > 20000 && v < 80000) {
      var ms = Math.round((v - 25569) * 86400000);
      var d = new Date(ms);
      return new Date(d.getUTCFullYear(), d.getUTCMonth(), d.getUTCDate());
    }
    var t = s(v);
    var m = /^(\d{4})[-.\/](\d{1,2})[-.\/](\d{1,2})/.exec(t);
    if (m) return new Date(+m[1], +m[2] - 1, +m[3]);
    m = /^(\d{1,2})[-.\/](\d{1,2})/.exec(t);
    if (m) return { month: +m[1], day: +m[2] };
    return null;
  }

  /* aoa(2차원 배열) → { items:[{name,unit,deliveries:[{customer,day,qty}]}], date, dayDates, warn } */
  function parseOrderSheet(aoa, fileName, vendor) {
    var out = { fileName: fileName || '', vendor: vendor || '', items: [], date: null, dayDates: {}, warn: [] };
    if (!aoa || !aoa.length) { out.warn.push('시트가 비어 있습니다'); return out; }

    /* 머리글 행: '상품명' 이 있는 행 */
    var headRow = -1, nameCol = -1, unitCol = -1, custCol = -1, dayCols = {}, i, j;
    for (i = 0; i < Math.min(aoa.length, 30) && headRow < 0; i++) {
      for (j = 0; j < aoa[i].length; j++) {
        if (/상품명/.test(s(aoa[i][j]))) { headRow = i; nameCol = j; break; }
      }
    }
    if (headRow < 0) { out.warn.push('상품명 머리글을 찾지 못했습니다'); return out; }
    for (j = 0; j < aoa[headRow].length; j++) {
      var h = s(aoa[headRow][j]);
      if (/^단위$/.test(h)) unitCol = j;
      else if (/납품처|거래처/.test(h)) custCol = j;
      var dm = /[（(]\s*([월화수목금토])\s*[)）]/.exec(h);
      if (dm) {
        var day = dm[1];
        if (DAY_IX[day] < 5 && dayCols[day] === undefined) {
          dayCols[day] = j;
          var dd = excelDate(h);
          if (dd && dd.month) out.dayDates[day] = dd;
        }
      }
    }
    if (custCol < 0) { out.warn.push('납품처 열을 찾지 못했습니다'); return out; }
    if (!Object.keys(dayCols).length) { out.warn.push('요일 열(월~금)을 찾지 못했습니다'); return out; }

    /* 발주서 일자 */
    for (i = 0; i < Math.min(aoa.length, 6) && !out.date; i++) {
      for (j = 0; j < aoa[i].length; j++) {
        if (/일자|발주일/.test(s(aoa[i][j]))) {
          for (var k = j + 1; k < aoa[i].length; k++) {
            var d = excelDate(aoa[i][k]);
            if (d && d.getFullYear) { out.date = d; break; }
          }
          if (out.date) break;
        }
      }
    }
    if (!out.date) {
      for (i = 0; i < Math.min(aoa.length, 6) && !out.date; i++) {
        for (j = 0; j < aoa[i].length; j++) {
          var d2 = excelDate(aoa[i][j]);
          if (d2 && d2.getFullYear) { out.date = d2; break; }
        }
      }
    }

    var cur = null;
    for (i = headRow + 1; i < aoa.length; i++) {
      var row = aoa[i] || [];
      var nm = s(row[nameCol]);
      var cust = s(row[custCol]);
      if (nm) {
        cur = { name: nm, unit: s(row[unitCol]), deliveries: [] };
        out.items.push(cur);
      }
      if (!cur) continue;
      if (!cust || /품목\s*합계|^합계$/.test(cust)) continue;
      for (var di = 0; di < DAYS.length; di++) {
        var day2 = DAYS[di];
        var col = dayCols[day2];
        if (col === undefined) continue;
        var raw = row[col];
        if (raw === null || raw === undefined || s(raw) === '') continue;
        var qty = leadingNumber(raw);
        if (!qty) continue;
        cur.deliveries.push({ customer: cust, day: day2, qty: qty, raw: s(raw) });
      }
    }
    out.items = out.items.filter(function (it) { return it.name; });
    return out;
  }

  /* 발주서에서 주차(일요일 시작) 추천 */
  function weekFromOrders(orders) {
    var base = null, i, j;
    for (i = 0; i < orders.length && !base; i++) if (orders[i].date) base = orders[i].date;
    if (!base) {
      for (i = 0; i < orders.length && !base; i++) {
        var dd = orders[i].dayDates || {};
        for (j = 0; j < DAYS.length; j++) {
          var x = dd[DAYS[j]];
          if (x && x.month && orders[i].date) { base = new Date(orders[i].date.getFullYear(), x.month - 1, x.day); break; }
        }
      }
    }
    if (!base) return null;
    var d = new Date(base.getFullYear(), base.getMonth(), base.getDate());
    var dow = d.getDay();               // 0=일
    var sunday = new Date(d.getTime() - dow * 86400000);
    var monday = new Date(sunday.getTime() + 86400000);
    var saturday = new Date(sunday.getTime() + 6 * 86400000);
    return {
      label: (sunday.getMonth() + 1) + '/' + sunday.getDate() + ' 일주',
      ymd: String(sunday.getFullYear()).slice(2) + pad2(sunday.getMonth() + 1) + pad2(sunday.getDate()),
      sunday: sunday, monday: monday, saturday: saturday,
      from: monday, to: saturday
    };
  }

  /* '12/13 일주' → {y,m,d} (연도는 fallbackYear) */
  function parseWeekLabel(label, fallbackYear) {
    var m = /(\d{1,2})\s*\/\s*(\d{1,2})/.exec(s(label));
    if (!m) return null;
    var mo = +m[1], da = +m[2], y = fallbackYear || new Date().getFullYear();
    var d = new Date(y, mo - 1, da);
    if (d.getMonth() !== mo - 1) d = new Date(y, mo - 1, da);
    return { y: d.getFullYear(), m: d.getMonth() + 1, d: d.getDate() };
  }
  function summaryFileName(label, fallbackYear) {
    var p = parseWeekLabel(label, fallbackYear);
    if (!p) return '생산개요.xlsx';
    return '생산개요 ' + String(p.y).slice(2) + pad2(p.m) + pad2(p.d) + '일주.xlsx';
  }

  /* ══ 생산개요 품목 목록 만들기 ════════════════════════════ */
  function normName(t) {
    return s(t)
      .replace(/\[[^\]]*\]/g, ' ')
      .replace(/\([^)]*$/g, ' ')
      .replace(/[\u3000]/g, ' ')
      .replace(/아이스|냉동|급냉/g, ' ')
      .replace(/\d+(?:\.\d+)?\s*(?:kg|g|그램|킬로)(?![가-힣])/gi, ' ')
      .replace(/용기|박스|팩|봉지|개입/g, ' ')
      .replace(/[^가-힣a-zA-Z0-9]/g, '')
      .toLowerCase();
  }
  function gramsInName(t) {
    var text = s(t);
    if (/\d\s*kg/i.test(text)) return null;
    var m = /(\d+(?:\.\d+)?)\s*g(?![가-힣a-zA-Z])/i.exec(text);
    return m ? parseFloat(m[1]) : null;
  }
  function variantInName(t) {
    var text = s(t);
    if (/조각/.test(text)) return '조각';
    if (/그대로/.test(text)) return '그대로';
    if (/[（(]\s*통\s*[)）]/.test(text)) return '통';
    return '';
  }
  /* 손질 표현은 과일 이름이 아니라 그 앞뒤에 붙는 말이다.
   *  '조각배' → '배', '깐오렌지' → '오렌지', '홍시(그대로)' → '홍시'
   *  생산개요의 품목 이름에는 '조각'·'그대로'가 D열(조각/통/그대로)로만 붙으므로,
   *  상품명에서 이것을 떼어 낸 이름으로도 견줘 본다. ('조각과일'처럼 다른 말에 붙은 경우를
   *  망치지 않도록 뗀 이름과 뗀 채로 둔 이름을 모두 견주어 높은 쪽을 쓴다)
   */
  var PREP_WORDS = /조각|그대로|깐/g;
  function nameCores(t) {
    var core = normName(t);
    var bare = core.replace(PREP_WORDS, '');
    return bare && bare !== core ? [core, bare] : [core];
  }

  /* 생산개요 시트 → 품목 행 목록
   * 시트 구조: 품목 블록의 이름은 블록 끝(소계 행) B열에 있고, '도시락/모듬'처럼
   * 줄마다 이름이 붙는 블록도 있다. 그래서 구간(앞 소계행 다음 ~ 이번 소계행 전) 안에서
   * 이름이 한 번도 안 나오면 구간 끝의 이름을, 아니면 줄별 이름(또는 바로 위 이름)을 쓴다.
   */
  function buildCatalog(sheet, sst) {
    var entries = [], byRow = {}, r;
    var maxRow = 0;
    for (r in sheet.cells) maxRow = Math.max(maxRow, splitRef(r).row);
    var col = function (c, row) { return sheet.cells[c + row]; };
    var txt = function (c, row) { return s(cellText(col(c, row), sst)); };

    function sectionOf(row) { return row >= 297 ? '기타' : (row >= 212 ? '냉동' : '신선'); }

    /* 구간 경계: D열 '소계' 행, 또는 B열이 '...합계' 인 행 */
    var ends = [];
    for (r = 39; r <= maxRow; r++) {
      var d = txt('D', r), b = txt('B', r);
      if (d === '소계' || /합계/.test(b)) ends.push({ row: r, name: b });
    }
    var bounds = [38].concat(ends.map(function (e) { return e.row; }));

    for (var si = 1; si < bounds.length; si++) {
      var from = bounds[si - 1] + 1, to = bounds[si] - 1;
      var endName = (ends[si - 1] && ends[si - 1].name) || '';
      var cur = '';
      for (r = from; r <= to; r++) {
        var bName = txt('B', r), cVal = col('C', r), dVal = txt('D', r);
        if (bName) cur = bName;
        if (!cVal) continue;
        if (bName && /^\d+(\.\d+)?$/.test(bName)) continue;
        var cTxt = s(cellText(cVal, sst));
        var weight = null, unit = '';
        if (/^\d+(\.\d+)?$/.test(cTxt)) weight = parseFloat(cTxt);
        else unit = cTxt;
        var name = cur || endName;
        if (!name) continue;
        var variant = dVal && dVal !== '소계' ? dVal : '';
        var entry = {
          row: r, name: name, weight: weight, unit: unit, variant: variant,
          section: sectionOf(r), norm: normName(name),
          label: labelOf(name, weight, unit, variant)
        };
        entries.push(entry);
        byRow[r] = entry;
      }
    }
    return { entries: entries, byRow: byRow };
  }

  function labelOf(name, weight, unit, variant) {
    var parts = [name];
    if (weight) parts.push(weight + 'g');
    else if (unit) parts.push('(' + unit + ')');
    if (variant) parts.push(variant);
    return parts.join(' ');
  }

  /* ══ 상품명 매칭 ═════════════════════════════════════════ */
  function bigrams(str) {
    var out = {}, i;
    for (i = 0; i < str.length - 1; i++) { var g = str.substr(i, 2); out[g] = (out[g] || 0) + 1; }
    return out;
  }
  function dice(a, b) {
    if (!a || !b) return 0;
    if (a === b) return 1;
    var A = bigrams(a), B = bigrams(b), inter = 0, k, na = 0, nb = 0;
    for (k in A) { na += A[k]; if (B[k]) inter += Math.min(A[k], B[k]); }
    for (k in B) nb += B[k];
    return (2 * inter) / (na + nb);
  }

  function matchProduct(name, catalog) {
    var core = normName(name), cores = nameCores(name), grams = gramsInName(name), variant = variantInName(name);
    var best = [], i, e, score, nn;
    for (i = 0; i < catalog.entries.length; i++) {
      e = catalog.entries[i];
      if (grams != null && e.weight != null && Math.abs(e.weight - grams) > 0.001) continue;
      if (grams != null && e.weight == null && e.unit && !/^(g|그램)$/.test(e.unit)) continue;
      /* 상품명에 단량이 있는데 이름만 있고 단량·단위가 없는 품목줄(빈 C열)은 고를 수 없다 */
      if (grams != null && e.weight == null && !e.unit) continue;
      nn = e.norm;
      score = 0;
      for (var ci = 0; ci < cores.length; ci++) score = Math.max(score, nameScore(cores[ci], nn));
      if (variant && e.variant === variant) score += 0.08;
      if (variant && e.variant && e.variant !== variant) score -= 0.25;
      if (grams != null && e.weight != null) score += 0.05;
      if (score > 0) best.push({ entry: e, score: score });
    }
    best.sort(function (x, y) { return y.score - x.score || x.entry.row - y.entry.row; });
    var top = best[0] || null, second = best[1] || null;
    var confident = !!top && top.score >= 0.6 && (!second || top.score - second.score > 0.03);
    return { best: top, second: second, confident: confident, grams: grams, variant: variant, norm: core, cores: cores };
  }

  /* 상품명 한 갈래와 품목 이름의 점수 (0~1)
   *  상품명은 앞머리가 그 품목을 가장 잘 가리킨다: '애플망고다이스' → '애플 다이스'
   */
  function nameScore(core, nn) {
    if (!core || !nn) return 0;
    if (core === nn) return 1;
    var score = dice(core, nn);
    if (core.slice(0, 2) === nn.slice(0, 2)) score += 0.3;
    else if (core.indexOf(nn) === 0) score += 0.1;
    else if (core.indexOf(nn) > 0) score += 0.05;
    return score;
  }

  function mapKey(name) {
    return normName(name) + '|' + (gramsInName(name) || '');
  }

  /* 상품명 → { row, label, source:'saved'|'auto'|'none', confident } */
  function resolveProducts(names, catalog, saved) {
    var out = {}, i, name, key, hit, m;
    for (i = 0; i < names.length; i++) {
      name = names[i];
      key = mapKey(name);
      hit = saved && saved[key];
      if (hit && catalog.byRow[hit.row]) {
        out[name] = { row: hit.row, label: catalog.byRow[hit.row].label, source: 'saved', confident: true };
        continue;
      }
      m = matchProduct(name, catalog);
      if (m.best && (m.confident || m.best.score >= 0.45)) {
        out[name] = { row: m.best.entry.row, label: m.best.entry.label, source: 'auto', confident: m.confident,
          alt: m.second ? m.second.entry : null };
      } else {
        out[name] = { row: null, label: '', source: 'none', confident: false };
      }
    }
    return out;
  }

  /* ══ 칸 계산 ═════════════════════════════════════════════ */
  var DAY_COLS = {
    singsing: { '월': ['Y', 'Z'], '화': ['AA', 'AB'], '수': ['AC', 'AD'], '목': ['AE', 'AF'], '금': ['AG', 'AH'] },
    barmi: { '월': ['AQ', 'AR'], '화': ['AS', 'AT'], '수': ['AU', 'AV'], '목': ['AW', 'AX'], '금': ['AY', 'AZ'] }
  };
  function agencyChar(vendor) { return vendor === 'barmi' ? 'b' : 's'; }
  function isAgency(customer, vendor) {
    var c = s(customer).charAt(0).toLowerCase();
    return c === agencyChar(vendor);
  }
  function dayCell(vendor, day, agency) {
    var pair = (DAY_COLS[vendor] || {})[day];
    if (!pair) return null;
    return agency ? pair[0] : pair[1];
  }

  /* orders + 연결 + 기초재고 → 패치할 칸 { b2, cells:{ref:number}, agg:[...] } */
  function makeInputs(opts) {
    var orders = opts.orders || [], resolved = opts.resolved || {}, stock = opts.stock || {};
    var cells = {}, agg = {}, i, j, k, order, item, key, res, delivery, vendor, col, ref, agency;
    var missing = [], skipped = 0;
    for (i = 0; i < orders.length; i++) {
      order = orders[i];
      vendor = order.vendor === 'barmi' ? 'barmi' : 'singsing';
      for (j = 0; j < order.items.length; j++) {
        item = order.items[j];
        res = resolved[item.name];
        if (!res || !res.row) {
          if (item.deliveries.length && missing.indexOf(item.name) < 0) missing.push(item.name);
          continue;
        }
        for (k = 0; k < item.deliveries.length; k++) {
          delivery = item.deliveries[k];
          agency = isAgency(delivery.customer, vendor);
          col = dayCell(vendor, delivery.day, agency);
          if (!col) continue;
          ref = col + res.row;
          cells[ref] = (cells[ref] || 0) + delivery.qty;
          key = res.row + '|' + delivery.day;
          if (!agg[key]) agg[key] = { row: res.row, day: delivery.day, label: res.label, total: 0, agency: 0, metro: 0, customers: [] };
          agg[key].total += delivery.qty;
          if (agency) agg[key].agency += delivery.qty; else agg[key].metro += delivery.qty;
          agg[key].customers.push(delivery.customer + ' ' + delivery.qty);
        }
      }
    }
    for (var row in stock) {
      if (stock[row] === null || stock[row] === undefined || stock[row] === '') continue;
      var q = Number(stock[row]);
      if (!isFinite(q) || q === 0) continue;
      cells['E' + row] = q;
    }
    var aggList = [];
    for (key in agg) aggList.push(agg[key]);
    aggList.sort(function (a, b) { return a.row - b.row || DAYS.indexOf(a.day) - DAYS.indexOf(b.day); });
    return { b2: opts.weekLabel || '', cells: cells, agg: aggList, missing: missing, skipped: skipped };
  }

  /* ══ sheet1.xml 패치 ═════════════════════════════════════ */
  function cellInner(prefix, kind, value) {
    var p = prefix;
    if (kind === 'n') return '<' + p + 'v>' + fmtNum(value) + '</' + p + 'v>';
    return '<' + p + 'is><' + p + 't xml:space="preserve">' + encodeXml(value) + '</' + p + 't></' + p + 'is>';
  }
  function withType(attrText, t) {
    var a = String(attrText).replace(/\s+t\s*=\s*"[^"]*"/g, '');
    return t ? a + ' t="' + t + '"' : a;
  }

  /* 한 행의 XML 안에서 칸들을 바꾼다. changes: {ref: {kind, value}} */
  function rewriteRow(rowXml, rowAttrText, body, changes, prefix) {
    var p = prefix;
    var cellRe = new RegExp('<' + p + 'c\\b([^>]*?)(?:/>|>([\\s\\S]*?)</' + p + 'c>)', 'g');
    var parts = [], last = 0, m, list = [];
    while ((m = cellRe.exec(body))) {
      list.push({ start: m.index, end: cellRe.lastIndex, attrs: m[1], body: m[2] || '', raw: m[0], changed: false });
    }
    var changed = Object.keys(changes || {});
    if (!changed.length) return rowXml;

    for (var i = 0; i < changed.length; i++) {
      var ref = changed[i], spec = changes[ref];
      var wantCol = splitRef(ref).c;
      var found = null, at = -1, j;
      for (j = 0; j < list.length; j++) {
        var a = parseAttrs(list[j].attrs);
        if (a.r === ref) { found = list[j]; at = j; break; }
      }
      if (found) {
        found.attrs = withType(found.attrs, spec.kind === 's' ? 'inlineStr' : '');
        found.body = cellInner(p, spec.kind, spec.value);
        found.changed = true;
      } else {
        var newAttrs = ' r="' + ref + '"' + (spec.style != null ? ' s="' + spec.style + '"' : '') +
          (spec.kind === 's' ? ' t="inlineStr"' : '');
        var newCell = { start: -1, end: -1, attrs: newAttrs, body: cellInner(p, spec.kind, spec.value), newCell: true };
        var insertAt = list.length;
        for (j = 0; j < list.length; j++) {
          var ac = parseAttrs(list[j].attrs).r;
          if (ac && splitRef(ac).c > wantCol) { insertAt = j; break; }
        }
        list.splice(insertAt, 0, newCell);
      }
    }
    /* 다시 조립 */
    var out = '';
    for (i = 0; i < list.length; i++) {
      var c = list[i];
      if (!c.changed && c.raw) { out += c.raw; continue; }
      out += '<' + p + 'c' + c.attrs + '>' + c.body + '</' + p + 'c>';
    }
    return '<' + p + 'row' + rowAttrText + '>' + out + '</' + p + 'row>';
  }

  /* cells: {ref: {kind:'n'|'s', value}} → sheet xml 패치 */
  function applyCells(sheetXml, cells) {
    var p = sheetPrefix(sheetXml);
    var byRow = {}, ref;
    for (ref in cells) {
      var sp = splitRef(ref);
      if (!sp) continue;
      (byRow[sp.row] = byRow[sp.row] || {})[ref] = cells[ref];
    }
    var rowRe = new RegExp('<' + p + 'row\\b([^>]*?)(?:/>|>([\\s\\S]*?)</' + p + 'row>)', 'g');
    var out = '', last = 0, m;
    while ((m = rowRe.exec(sheetXml))) {
      var r = parseInt(parseAttrs(m[1]).r, 10);
      out += sheetXml.slice(last, m.index);
      if (byRow[r]) out += rewriteRow(m[0], m[1], m[2] || '', byRow[r], p);
      else out += m[0];
      last = rowRe.lastIndex;
    }
    out += sheetXml.slice(last);
    return out;
  }

  function ensureFullCalc(workbookXml) {
    var re = /<([A-Za-z0-9]+:)?calcPr\b([^>]*?)\/>/;
    var m = re.exec(workbookXml);
    if (m) {
      if (/fullCalcOnLoad/.test(m[2])) return workbookXml;
      return workbookXml.replace(re, function (all, pre, attrs) {
        return '<' + (pre || '') + 'calcPr' + attrs + ' fullCalcOnLoad="1"/>';
      });
    }
    return workbookXml.replace(/<\/([A-Za-z0-9]+:)?workbook>/, function (all, pre) {
      return '<' + (pre || '') + 'calcPr fullCalcOnLoad="1"/>' + all;
    });
  }

  /* 채울 칸만 패치한 sheet1.xml */
  function patchSheetForInputs(sheetXml, inputs) {
    var cells = {};
    if (inputs.b2) cells['B2'] = { kind: 's', value: inputs.b2 };
    for (var ref in inputs.cells) cells[ref] = { kind: 'n', value: inputs.cells[ref] };
    return applyCells(sheetXml, cells);
  }

  /* 수식 칸의 계산된 값을 <v> 캐시로 다시 써 넣는다. 수식(<f>)은 그대로 둔다. */
  function refreshCachedValues(sheetXml, sst) {
    var sheet = parseSheet(sheetXml);
    var ev = evaluateSheet(sheet, sst);
    var p = sheet.prefix;
    var rowRe = new RegExp('<' + p + 'row\\b([^>]*?)(?:/>|>([\\s\\S]*?)</' + p + 'row>)', 'g');
    var cellRe = new RegExp('<' + p + 'c\\b[^>]*?/>|<' + p + 'c\\b[^>]*?>[\\s\\S]*?</' + p + 'c>', 'g');
    var vRe = new RegExp('<' + p + 'v\\b[^>]*>[\\s\\S]*?</' + p + 'v>|<' + p + 'v\\b[^>]*/>');
    var out = '', last = 0, m;
    while ((m = rowRe.exec(sheetXml))) {
      var body = m[2] || '';
      out += sheetXml.slice(last, m.index);
      last = rowRe.lastIndex;
      if (!body) { out += m[0]; continue; }
      var rowXml = '<' + p + 'row' + m[1] + '>';
      var clast = 0, cm;
      cellRe.lastIndex = 0;
      while ((cm = cellRe.exec(body))) {
        rowXml += body.slice(clast, cm.index);
        clast = cellRe.lastIndex;
        var cellXml = cm[0];
        var refM = /\br="([A-Z]{1,3}\d+)"/.exec(cellXml);
        var info = refM ? sheet.cells[refM[1]] : null;
        if (!info || !info.f) { rowXml += cellXml; continue; }
        var v = ev.value(info.ref);
        var inner = info.f.xml || '';
        var numText = typeof v === 'number' ? fmtNum(v) : encodeXml(v == null ? '' : String(v));
        var rest = info.body.replace(vRe, '');
        inner = rest.replace(/\s+$/, '') + '<' + p + 'v>' + numText + '</' + p + 'v>';
        var open = /^<[^>]*>/.exec(cellXml)[0];
        rowXml += open + inner + '</' + p + 'c>';
      }
      rowXml += body.slice(clast) + '</' + p + 'row>';
      out += rowXml;
    }
    out += sheetXml.slice(last);
    return out;
  }

  /* ══ 요약본(A~R, 값만, 0행 제거) ══════════════════════════ */
  var LAST_SUMMARY_COL = 18; /* R */

  function buildSummarySheet(sheetXml, sst) {
    var sheet = parseSheet(sheetXml);
    var p = sheet.prefix;
    var ev = evaluateSheet(sheet, sst);
    var cellVal = function (ref) { var v = ev.value(ref); return v; };

    var keep = [], origRows = {};
    sheet.rows.forEach(function (row) {
      if (!row.cells || !row.cells.length) return;   /* 빈 줄은 옮기지도 세지도 않는다 */
      origRows[row.r] = row;
      var has = false;
      for (var c = 7; c <= LAST_SUMMARY_COL && !has; c++) {
        var ref = numToCol(c) + row.r, cell = sheet.cells[ref];
        if (!cell) continue;
        var v = cellVal(ref);
        if (typeof v === 'number') { if (v !== 0) has = true; }
        else if (s(v) !== '') has = true;
      }
      if (has) keep.push(row.r);
    });

    /* 머리글 보호: 값이 모두 0이어도 남겨야 하는 줄 */
    var PROTECT = { 2: 1, 3: 1, 4: 1, 5: 1, 6: 1, 30: 1, 31: 1, 32: 1, 212: 1, 213: 1, 214: 1 };
    sheet.rows.forEach(function (row) {
      if (keep.indexOf(row.r) >= 0) return;
      if (PROTECT[row.r]) { keep.push(row.r); return; }
      var b = s(cellText(sheet.cells['B' + row.r], sst));
      if (/신선과일|냉동과일|주간 생산개요|일주/.test(b)) keep.push(row.r);
    });
    /* 묶음 이름줄(예: '작업량총계', '냉동 작업량'): 아래 줄이 하나라도 남으면 이름줄도 남긴다 */
    sheet.merges.forEach(function (ref) {
      var ab = ref.split(':');
      var A = splitRef(ab[0]), B = splitRef(ab[1] || ab[0]);
      if (!A || !B || A.c !== B.c || B.row <= A.row) return;
      if (keep.indexOf(A.row) >= 0) return;
      var label = s(cellText(sheet.cells[numToCol(A.c) + A.row], sst));
      if (!label) return;
      for (var r2 = A.row + 1; r2 <= B.row; r2++) {
        if (keep.indexOf(r2) >= 0) { keep.push(A.row); return; }
      }
    });
    keep.sort(function (a, b) { return a - b; });

    /* 행 번호: 위에서 지운 행 수만큼만 당긴다(원래 행 번호 유지) */
    var keepSet = {};
    keep.forEach(function (r) { keepSet[r] = 1; });
    var removedSoFar = 0, mapRow = {};
    sheet.rows.forEach(function (row) {
      if (!row.cells || !row.cells.length) return;
      if (keepSet[row.r]) mapRow[row.r] = row.r - removedSoFar;
      else removedSoFar++;
    });

    /* sheetData 재구성 */
    var sheetData = '<' + p + 'sheetData>';
    keep.forEach(function (r) {
      var row = origRows[r];
      var attrs = row.attrs;
      attrs.r = String(mapRow[r]);
      if (attrs.spans) attrs.spans = '2:' + LAST_SUMMARY_COL;
      var xml = '';
      var refs = row.cells.slice().sort(function (a, b) { return splitRef(a).c - splitRef(b).c; });
      refs.forEach(function (ref) {
        var sp = splitRef(ref);
        if (sp.c > LAST_SUMMARY_COL) return;
        var cell = sheet.cells[ref];
        var newRef = sp.col + mapRow[r];
        var a = cell.attrs;
        a.r = newRef;
        var attrText = ' r="' + newRef + '"' + (a.s != null ? ' s="' + a.s + '"' : '');
        if (cell.f) {
          var v = cellVal(ref);
          if (typeof v === 'number') {
            xml += '<' + p + 'c' + attrText + '><' + p + 'v>' + fmtNum(v) + '</' + p + 'v></' + p + 'c>';
          } else {
            xml += '<' + p + 'c' + attrText + ' t="str"><' + p + 'v>' + encodeXml(v == null ? '' : v) + '</' + p + 'v></' + p + 'c>';
          }
        } else if (cell.t === 's') {
          xml += '<' + p + 'c' + attrText + ' t="s"><' + p + 'v>' + (cell.v || 0) + '</' + p + 'v></' + p + 'c>';
        } else if (cell.t === 'inlineStr') {
          xml += '<' + p + 'c' + attrText + ' t="inlineStr"><' + p + 'is><' + p + 't xml:space="preserve">' +
            encodeXml(cell.is || '') + '</' + p + 't></' + p + 'is></' + p + 'c>';
        } else if (cell.v != null && cell.v !== '') {
          xml += '<' + p + 'c' + attrText + '><' + p + 'v>' + cell.v + '</' + p + 'v></' + p + 'c>';
        } else {
          xml += '<' + p + 'c' + attrText + '/>';
        }
      });
      var rowAttr = ' r="' + mapRow[r] + '"';
      for (var k in attrs) { if (k !== 'r' && k !== 'spans') rowAttr += ' ' + k + '="' + attrs[k] + '"'; }
      if (attrs.spans) rowAttr += ' spans="2:' + LAST_SUMMARY_COL + '"';
      sheetData += '<' + p + 'row' + rowAttr + '>' + xml + '</' + p + 'row>';
    });
    sheetData += '</' + p + 'sheetData>';

    /* 머지 다시 매핑 */
    var merges = [];
    sheet.merges.forEach(function (ref) {
      var ab = ref.split(':');
      var A = splitRef(ab[0]), B = splitRef(ab[1] || ab[0]);
      if (!A || !B) return;
      if (A.c > LAST_SUMMARY_COL || B.c > LAST_SUMMARY_COL) return;
      var startRow = -1, endRow = -1;
      for (var i = 0; i < keep.length; i++) {
        if (keep[i] >= A.row && keep[i] <= B.row) { if (startRow < 0) startRow = mapRow[keep[i]]; endRow = mapRow[keep[i]]; }
      }
      if (startRow < 0) return;
      if (startRow === endRow && A.c === B.c) return;   /* 한 칸으로 줄어든 병합은 버린다 */
      var ref2 = numToCol(A.c) + startRow + ':' + numToCol(B.c) + endRow;
      merges.push(ref2);
    });

    /* 원본 xml 조립 */
    var xml2 = sheetXml;
    var dataRe = new RegExp('<' + p + 'sheetData\\b[\\s\\S]*?</' + p + 'sheetData>');
    xml2 = xml2.replace(dataRe, sheetData.replace(/\$/g, '$$$$'));
    var mergeRe = new RegExp('<' + p + 'mergeCells\\b[^>]*>[\\s\\S]*?</' + p + 'mergeCells>');
    var mergeXml = merges.length ? '<' + p + 'mergeCells count="' + merges.length + '">' +
      merges.map(function (r) { return '<' + p + 'mergeCell ref="' + r + '"/>'; }).join('') +
      '</' + p + 'mergeCells>' : '';
    if (mergeRe.test(xml2)) xml2 = xml2.replace(mergeRe, mergeXml.replace(/\$/g, '$$$$'));
    else if (mergeXml) xml2 = xml2.replace(new RegExp('</' + p + 'sheetData>'), function (all) { return all + mergeXml; });
    /* 댓글(메모) 연결 해제 */
    xml2 = xml2.replace(new RegExp('<' + p + 'legacyDrawing\\b[^>]*/>', 'g'), '');
    /* dimension */
    var maxNew = keep.length ? mapRow[keep[keep.length - 1]] : 1;
    xml2 = xml2.replace(new RegExp('<' + p + 'dimension\\b[^>]*?ref="[^"]*"[^>]*/>'),
      '<' + p + 'dimension ref="B2:R' + maxNew + '"/>');
    /* R열 밖 열 너비 정리 */
    xml2 = xml2.replace(new RegExp('<' + p + 'col\\b([^>]*?)/>', 'g'), function (all, attrs) {
      var a = parseAttrs(attrs);
      var min = parseInt(a.min, 10), max = parseInt(a.max, 10);
      if (min > LAST_SUMMARY_COL) return '';
      if (max > LAST_SUMMARY_COL) { a.max = String(LAST_SUMMARY_COL); }
      var out = '<' + p + 'col';
      out += ' min="' + a.min + '" max="' + a.max + '"';
      for (var k in a) if (k !== 'min' && k !== 'max') out += ' ' + k + '="' + a[k] + '"';
      return out + '/>';
    });
    return { xml: xml2, keptRows: keep.length, removedRows: sheet.rows.length - keep.length, mapRow: mapRow };
  }

  /* ══ ZIP 조립 (JSZip 주입) ═══════════════════════════════ */
  var SHEET_PATH = 'xl/worksheets/sheet1.xml';

  async function buildFull(JSZip, templateBytes, inputs) {
    var zip = await JSZip.loadAsync(templateBytes);
    var sheetXml = await zip.file(SHEET_PATH).async('string');
    var sstXml = zip.file('xl/sharedStrings.xml') ? await zip.file('xl/sharedStrings.xml').async('string') : '';
    var sst = parseSharedStrings(sstXml);
    var patched = patchSheetForInputs(sheetXml, inputs);
    patched = refreshCachedValues(patched, sst);
    zip.file(SHEET_PATH, patched);
    if (zip.file('xl/workbook.xml')) {
      var wbXml = await zip.file('xl/workbook.xml').async('string');
      zip.file('xl/workbook.xml', ensureFullCalc(wbXml));
    }
    return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE', compressionOptions: { level: 6 } });
  }

  async function buildSummary(JSZip, templateBytes, inputs) {
    var zip = await JSZip.loadAsync(templateBytes);
    var sheetXml = await zip.file(SHEET_PATH).async('string');
    var sstXml = zip.file('xl/sharedStrings.xml') ? await zip.file('xl/sharedStrings.xml').async('string') : '';
    var sst = parseSharedStrings(sstXml);
    var patched = patchSheetForInputs(sheetXml, inputs);
    var res = buildSummarySheet(patched, sst);
    zip.file(SHEET_PATH, res.xml);
    /* 댓글/메모는 행이 밀려 어긋나므로 뺀다 */
    ['xl/comments1.xml', 'xl/drawings/vmlDrawing1.vml', 'xl/worksheets/_rels/sheet1.xml.rels'].forEach(function (p) {
      if (zip.file(p)) zip.remove(p);
    });
    if (zip.file('[Content_Types].xml')) {
      var ct = await zip.file('[Content_Types].xml').async('string');
      ct = ct.replace(/<Override[^>]*PartName\s*=\s*"\/xl\/comments1\.xml"[^>]*\/>/g, '');
      zip.file('[Content_Types].xml', ct);
    }
    zip.file(SHEET_PATH, res.xml);
    var bytes = await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE', compressionOptions: { level: 6 } });
    return { bytes: bytes, keptRows: res.keptRows, removedRows: res.removedRows, sheetXml: res.xml, mapRow: res.mapRow };
  }

  return {
    /* 유틸 */
    colToNum: colToNum, numToCol: numToCol, splitRef: splitRef, fmtNum: fmtNum, encodeXml: encodeXml,
    /* 읽기 */
    parseSharedStrings: parseSharedStrings, parseSheet: parseSheet, cellText: cellText, cellNumber: cellNumber,
    evaluateSheet: evaluateSheet, evalFormula: evalFormula,
    /* 발주서 */
    parseOrderSheet: parseOrderSheet, weekFromOrders: weekFromOrders, summaryFileName: summaryFileName,
    parseWeekLabel: parseWeekLabel, DAYS: DAYS,
    /* 품목 · 매칭 */
    buildCatalog: buildCatalog, matchProduct: matchProduct, resolveProducts: resolveProducts,
    normName: normName, gramsInName: gramsInName, variantInName: variantInName, mapKey: mapKey, labelOf: labelOf,
    nameCores: nameCores, nameScore: nameScore,
    /* 계산 */
    makeInputs: makeInputs, dayCell: dayCell, isAgency: isAgency, DAY_COLS: DAY_COLS,
    /* 파일 만들기 */
    patchSheetForInputs: patchSheetForInputs, refreshCachedValues: refreshCachedValues,
    ensureFullCalc: ensureFullCalc, buildSummarySheet: buildSummarySheet,
    buildFull: buildFull, buildSummary: buildSummary, SHEET_PATH: SHEET_PATH
  };
});
