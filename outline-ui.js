/* outline-ui.js — 2단계 '생산개요 제작' 화면 (파일 읽기 · 매칭 · 기초재고 · 다운로드) */
(function () {
  'use strict';

  var XLSX = window.XLSX;
  var OL = window.FOOutline;
  var JSZip = window.JSZip;

  var TPL_URL = 'assets/outline-template.xlsx';
  var SAVE_KEY = 'fruit-helper.outline.mappings.v1';
  var ADD_KEY = 'fruit-helper.outline.additions.v1';
  var VENDOR_LABEL = { singsing: '싱싱플러스', barmi: '바르미' };
  var DAYS = OL.DAYS;

  var $ = function (id) { return document.getElementById(id); };
  var state = {
    orders: { singsing: [], barmi: [] },
    tplBase: null,        // 양식 그대로 { bytes, sheetXml, sst, label }
    tpl: null,            // 새 행을 넣은 상태 { bytes, sheetXml, catalog, sst, label }
    expanded: null,       // { byKey, inverse, inserts, warnings }
    resolved: {},
    stock: {},
    weekLabel: '',
    weekAuto: true,
    saved: loadSaved(),
    additions: loadAdditions(),   // { items:{key:{name,unit}}, grams:{key:{fruit,grams}} }
    built: null,
    busy: false
  };

  /* ── 저장된 연결 · 새 행 ────────────────────────────────── */
  function loadSaved() {
    try {
      var raw = localStorage.getItem(SAVE_KEY);
      return raw ? JSON.parse(raw) : {};
    } catch (e) { return {}; }
  }
  function saveSaved() {
    try { localStorage.setItem(SAVE_KEY, JSON.stringify(state.saved)); } catch (e) { /* 무시 */ }
  }
  function loadAdditions() {
    try {
      var raw = localStorage.getItem(ADD_KEY);
      var v = raw ? JSON.parse(raw) : null;
      return v && v.items && v.grams ? v : { items: {}, grams: {} };
    } catch (e) { return { items: {}, grams: {} }; }
  }
  function saveAdditions() {
    try { localStorage.setItem(ADD_KEY, JSON.stringify(state.additions)); } catch (e) { /* 무시 */ }
  }

  /* ── 작은 도우미 ─────────────────────────────────────────── */
  function el(tag, cls, text) {
    var n = document.createElement(tag);
    if (cls) n.className = cls;
    if (text != null) n.textContent = text;
    return n;
  }
  function setStatus(t) { $('status').textContent = t || ''; }
  function setBusy(on, msg) {
    state.busy = on;
    var b = $('olBusy');
    b.hidden = !on;
    if (msg) b.textContent = msg;
    $('olBuild').disabled = on || !canBuild();
  }
  function canBuild() {
    return state.tpl && allOrders().length > 0;
  }
  function allOrders() {
    return state.orders.singsing.concat(state.orders.barmi);
  }
  function allProducts() {
    var seen = {}, out = [];
    allOrders().forEach(function (o) {
      o.items.forEach(function (it) {
        if (!seen[it.name]) { seen[it.name] = 1; out.push(it.name); }
      });
    });
    return out;
  }
  function invalidate() {
    state.built = null;
    $('olResult').hidden = true;
    $('olBuild').disabled = !canBuild();
  }

  /* ── 양식(생산개요 원본) ─────────────────────────────────── */
  function setTemplate(bytes, label) {
    return JSZip.loadAsync(bytes).then(function (zip) {
      return zip.file(OL.SHEET_PATH).async('string').then(function (sheetXml) {
        var sstFile = zip.file('xl/sharedStrings.xml');
        var p = sstFile ? sstFile.async('string') : Promise.resolve('');
        return p.then(function (sstXml) {
          state.tplBase = { bytes: bytes, sheetXml: sheetXml, sst: OL.parseSharedStrings(sstXml), label: label };
          refreshExpanded();
          resolveAll();
          render();
          return state.tpl;
        });
      });
    });
  }

  /* 새 품목·새 단량 행을 넣은 시트를 다시 만든다 (연결·재고 목록도 이 카탈로그를 쓴다) */
  function refreshExpanded() {
    if (!state.tplBase) { state.tpl = null; state.expanded = null; return; }
    var prev = state.expanded;
    var ex = OL.expandAdditions(state.tplBase.sheetXml, state.tplBase.sst, additionsForExpand());
    remapStock(prev, ex);
    state.expanded = ex;
    state.tpl = { bytes: state.tplBase.bytes, sheetXml: ex.sheetXml, catalog: ex.catalog,
      sst: state.tplBase.sst, label: state.tplBase.label, inserts: ex.inserts };
    var n = ex.inserts ? ex.inserts.length : 0;
    $('olTplName').textContent = state.tplBase.label + ' · 품목 ' + ex.catalog.entries.length + '개' +
      (n ? ' · 새로 넣은 행 ' + n + '개' : '');
    invalidate();
  }

  /* 새 행을 더 넣어 행 번호가 밀리면, 이미 넣어 둔 기초재고를 같은 줄로 따라 옮긴다 */
  function remapStock(prev, next) {
    if (!prev || !next) return;
    var moved = false, out = {};
    Object.keys(state.stock).forEach(function (k) {
      var row = parseInt(k, 10), target = null;
      if (prev.inverse && prev.inverse[row] != null) {
        var base = prev.inverse[row];
        target = next.rowMap && next.rowMap[base] != null ? next.rowMap[base] : row;
      } else {
        var info = null, i;
        for (i = 0; i < (prev.inserts || []).length; i++) if (prev.inserts[i].finalRow === row) info = prev.inserts[i];
        if (info) {
          for (i = 0; i < (next.inserts || []).length; i++) {
            var x = next.inserts[i];
            if (x.kind === info.kind && x.fruit === info.fruit && x.grams === info.grams && x.name === info.name) { target = x.finalRow; break; }
          }
        }
      }
      if (target == null) target = row;
      if (target !== row) moved = true;
      out[target] = state.stock[k];
    });
    if (moved) state.stock = out;
  }

  function additionsForExpand() {
    var items = [], grams = [];
    Object.keys(state.additions.items).forEach(function (k) {
      var it = state.additions.items[k];
      items.push({ key: k, name: it.name, unit: it.unit });
    });
    Object.keys(state.additions.grams).forEach(function (k) {
      var g = state.additions.grams[k];
      grams.push({ key: k, fruit: g.fruit, grams: g.grams });
    });
    return { items: items, grams: grams };
  }

  /* 새 단량 행을 넣을 수 있는 과일 블록 후보 (상품명과 닮은 순서) */
  function gramCandidates(name) {
    var grams = OL.gramsInName(name);
    if (grams == null || !state.expanded) return { grams: null, list: [] };
    var sst = state.tplBase.sst;
    var blocks = OL.findBlocks(state.expanded.model, sst);
    var cores = OL.nameCores(name);
    var list = [];
    blocks.forEach(function (b) {
      if (!b.name || /합계/.test(b.name)) return;
      if (b.lastRow < b.firstRow) return;
      var nn = OL.normName(b.name);
      var score = 0;
      cores.forEach(function (c) { score = Math.max(score, OL.nameScore(c, nn)); });
      if (score >= 0.35) list.push({ fruit: b.name, score: score });
    });
    list.sort(function (a, b) { return b.score - a.score; });
    return { grams: grams, list: list.slice(0, 3) };
  }

  function cleanProductName(name) {
    return String(name || '').replace(/^\s*\[[^\]]*\]\s*/, '').trim() || String(name || '');
  }
  function guessUnit(name) {
    var it = findOrderItem(name);
    if (it && it.unit) return it.unit;
    if (/\d\s*kg/i.test(name)) return 'kg';
    if (/\d\s*g(?![가-힣a-zA-Z])/i.test(name)) return '개';
    return '개';
  }
  function findOrderItem(name) {
    var found = null;
    allOrders().forEach(function (o) {
      o.items.forEach(function (it) { if (!found && it.name === name) found = it; });
    });
    return found;
  }

  function defaultTemplate() {
    if (state.busy || (state.tpl && state.tpl.label === '기본 양식')) {
      if (state.tpl) return Promise.resolve(state.tpl);
    }
    setBusy(true, '양식 여는 중…');
    return fetch(TPL_URL).then(function (r) {
      if (!r.ok) throw new Error('기본 양식을 불러오지 못했습니다 (' + r.status + ')');
      return r.arrayBuffer();
    }).then(function (buf) {
      return setTemplate(new Uint8Array(buf), '기본 양식');
    }).catch(function (e) {
      setStatus(e && e.message ? e.message : '기본 양식을 열지 못했습니다');
    }).then(function (v) {
      setBusy(false);
      return v;
    });
  }

  /* ── 발주서 읽기 ─────────────────────────────────────────── */
  function readAoa(file) {
    return new Promise(function (resolve, reject) {
      var fr = new FileReader();
      fr.onload = function () {
        try {
          var wb = XLSX.read(new Uint8Array(fr.result), { type: 'array', cellDates: false, raw: true });
          resolve({ names: wb.SheetNames, wb: wb });
        } catch (e) { reject(e); }
      };
      fr.onerror = function () { reject(new Error('파일을 읽지 못했습니다')); };
      fr.readAsArrayBuffer(file);
    });
  }

  function aoaOf(wb, name) {
    return XLSX.utils.sheet_to_json(wb.Sheets[name], { header: 1, raw: true, defval: null, blankrows: true });
  }

  function addFiles(vendor, fileList) {
    var files = Array.prototype.slice.call(fileList || []).filter(function (f) {
      return /\.(xls|xlsx|xlsm)$/i.test(f.name);
    });
    if (!files.length) { setStatus('엑셀 파일(.xls, .xlsx)만 넣을 수 있습니다.'); return; }
    setBusy(true, '발주서 읽는 중…');
    var i = 0;
    (function next() {
      if (i >= files.length) {
        resolveAll();
        render();
        setBusy(false);
        setStatus('');
        return;
      }
      var f = files[i++];
      var dup = state.orders[vendor].some(function (o) { return o.fileName === f.name && o.size === f.size; });
      if (dup) { next(); return; }
      readAoa(f).then(function (got) {
        var parsed = null;
        for (var s = 0; s < got.names.length && !parsed; s++) {
          var cand = OL.parseOrderSheet(aoaOf(got.wb, got.names[s]), f.name, vendor);
          if (cand.items.length) parsed = cand;
        }
        if (!parsed) parsed = OL.parseOrderSheet(aoaOf(got.wb, got.names[0]), f.name, vendor);
        parsed.size = f.size;
        state.orders[vendor].push(parsed);
        next();
      }).catch(function () {
        state.orders[vendor].push({ fileName: f.name, vendor: vendor, items: [], warn: ['파일을 열지 못함'], size: f.size });
        next();
      });
    })();
  }

  /* ── 상품 연결 ───────────────────────────────────────────── */
  function resolveAll() {
    if (!state.tpl) { state.resolved = {}; return; }
    state.resolved = OL.resolveProducts(allProducts(), state.tpl.catalog, state.saved,
      state.expanded ? state.expanded.byKey : null);
    if (!state.weekLabel || state.weekAuto) {
      var w = OL.weekFromOrders(allOrders());
      if (w) { state.weekLabel = w.label; state.weekAuto = true; $('olWeek').value = w.label.replace(/\s*일주$/, ''); }
    }
    renderWeekSrc();
  }

  function renderWeekSrc() {
    var el2 = $('olWeekSrc');
    var orders = allOrders().filter(function (o) { return o.date; });
    if (!orders.length) { el2.textContent = state.tpl ? '발주서를 올리면 주차를 채웁니다' : '양식 여는 중…'; return; }
    var w = OL.weekFromOrders(allOrders());
    if (!w) { el2.textContent = '발주서에서 날짜를 찾지 못했습니다 — 주차를 직접 넣어 주세요'; return; }
    var p = function (d) { return (d.getMonth() + 1) + '/' + d.getDate(); };
    var name = OL.summaryFileName(state.weekLabel || w.label, w.sunday.getFullYear());
    el2.textContent = '발주 주간 ' + p(w.monday) + '(월)~' + p(w.saturday) + '(토)' +
      (state.weekAuto ? '' : ' · 주차를 직접 고쳤습니다') + ' · 요약 파일 이름 ' + name;
  }

  function productNamesInUnresolved() {
    return allProducts().filter(function (n) {
      var r = state.resolved[n];
      return !r || !r.row || !r.confident;
    });
  }

  function rebuild() {
    refreshExpanded();
    resolveAll();
    render();
  }

  function insertedRowInfo(row) {
    var list = (state.expanded && state.expanded.inserts) || [];
    for (var i = 0; i < list.length; i++) if (list[i].finalRow === row) return list[i];
    return null;
  }

  function selectValueFor(name) {
    var r = state.resolved[name];
    if (!r || !r.row) return '';
    if (r.source === 'added') return 'r:' + r.row;
    var e = state.tpl.catalog.byRow[r.row];
    var base = e && e.baseRow != null ? e.baseRow : r.row;
    return 'b:' + base;
  }

  function makeSelect(name) {
    var sel = document.createElement('select');
    sel.className = 'link-select';
    sel.setAttribute('data-name', name);
    var none = el('option', null, '— 연결 안 함 —');
    none.value = '';
    sel.appendChild(none);
    var groups = { '신선': document.createElement('optgroup'), '냉동': document.createElement('optgroup'), '기타': document.createElement('optgroup') };
    groups['신선'].label = '신선과일';
    groups['냉동'].label = '냉동과일';
    groups['기타'].label = '기타';
    state.tpl.catalog.entries.forEach(function (e) {
      var added = e.baseRow == null;
      var o = el('option', null, e.label + (added ? ' · 새 행' : ' · ' + e.row + '행'));
      /* value 는 양식 기준 행(baseRow). 새 행이 끼어들어 행 번호가 밀려도 연결이 어긋나지 않는다 */
      o.value = added ? 'r:' + e.row : 'b:' + e.baseRow;
      (groups[e.section] || groups['기타']).appendChild(o);
    });
    ['신선', '냉동', '기타'].forEach(function (k) {
      if (groups[k].children.length) sel.appendChild(groups[k]);
    });

    /* 양식에 없는 새 품목·새 단량 행 */
    var add = document.createElement('optgroup');
    add.label = '새 행으로 추가';
    var oItem = el('option', null, '+ 새 품목으로 추가 (기타 영역)');
    oItem.value = 'new:item';
    add.appendChild(oItem);
    var cand = gramCandidates(name);
    if (cand.grams != null) {
      cand.list.forEach(function (c) {
        var og = el('option', null, '+ ' + c.fruit + '에 새 단량(' + cand.grams + 'g) 행 추가');
        og.value = 'new:gram:' + c.fruit + '|' + cand.grams;
        add.appendChild(og);
      });
    }
    sel.appendChild(add);

    sel.value = selectValueFor(name);
    sel.addEventListener('change', function () {
      var key = OL.mapKey(name);
      var v = sel.value;
      delete state.additions.items[key];
      delete state.additions.grams[key];
      delete state.saved[key];
      if (v === 'new:item') {
        state.additions.items[key] = { name: cleanProductName(name), unit: guessUnit(name), product: name };
      } else if (v.indexOf('new:gram:') === 0) {
        var parts = v.slice(9).split('|');
        state.additions.grams[key] = { fruit: parts[0], grams: parseFloat(parts[1]), product: name };
      } else if (v.indexOf('r:') === 0) {
        var row = parseInt(v.slice(2), 10);
        var info = insertedRowInfo(row);
        var entry = state.tpl.catalog.byRow[row];
        if (info && info.kind === 'gram') state.additions.grams[key] = { fruit: info.fruit, grams: info.grams, product: name };
        else if (info && info.kind === 'item') state.additions.items[key] = { name: info.name, unit: info.unit, product: name };
        else if (entry) state.saved[key] = { baseRow: entry.baseRow != null ? entry.baseRow : row, label: entry.label, name: name };
      } else if (v.indexOf('b:') === 0) {
        var base = parseInt(v.slice(2), 10);
        var be = state.tpl.catalog.byBaseRow[base];
        state.saved[key] = { baseRow: base, label: be ? be.label : '', name: name };
      }
      saveSaved();
      saveAdditions();
      rebuild();
    });
    return sel;
  }

  /* 새로 만든 행에 붙는 작은 편집칸 (단량 g · 단위) */
  function addedEditor(name) {
    var key = OL.mapKey(name);
    var wrap = el('span', 'lr-edit');
    var g = state.additions.grams[key];
    var it = state.additions.items[key];
    if (g) {
      var gi = document.createElement('input');
      gi.type = 'number';
      gi.className = 'lr-input';
      gi.min = '1';
      gi.step = 'any';
      gi.value = g.grams;
      gi.title = '단량(g)'; 
      gi.setAttribute('aria-label', '단량(g)');
      gi.addEventListener('change', function () {
        var v = parseFloat(gi.value);
        if (!isFinite(v) || v <= 0) { gi.value = g.grams; return; }
        state.additions.grams[key] = { fruit: g.fruit, grams: v, product: g.product };
        saveAdditions();
        rebuild();
      });
      wrap.appendChild(gi);
      wrap.appendChild(el('span', 'lr-unit', 'g'));
    } else if (it) {
      var ui = document.createElement('input');
      ui.type = 'text';
      ui.className = 'lr-input lr-input-wide';
      ui.value = it.unit || '';
      ui.title = '단위 (개·봉·kg)'; 
      ui.setAttribute('aria-label', '단위');
      ui.addEventListener('change', function () {
        state.additions.items[key] = { name: it.name, unit: ui.value.trim(), product: it.product };
        saveAdditions();
        rebuild();
      });
      wrap.appendChild(ui);
    }
    if (g || it) {
      var x = el('button', 'remove', '×');
      x.type = 'button';
      x.title = '새 행 지우기';
      x.addEventListener('click', function () {
        delete state.additions.grams[key];
        delete state.additions.items[key];
        saveAdditions();
        rebuild();
      });
      wrap.appendChild(x);
    }
    return wrap;
  }

  function renderLinks() {
    var block = $('olLink');
    var products = allProducts();
    if (!state.tpl || !products.length) { block.hidden = true; return; }
    block.hidden = false;

    var open = productNamesInUnresolved();
    var rows = $('olLinkRows');
    rows.textContent = '';
    var head = $('olLinkHead');

    if (open.length) {
      head.textContent = '연결이 필요한 상품명 ' + open.length + '개';
      head.className = 'is-warn';
      open.forEach(function (name) {
        var row = el('div', 'link-row');
        row.appendChild(el('span', 'lr-name', name));
        var guess = state.resolved[name];
        var wrap = el('div', 'lr-pick');
        wrap.appendChild(makeSelect(name));
        if (guess && guess.alt) wrap.appendChild(el('span', 'lr-alt', '비슷한 품목: ' + guess.alt.label + ' ' + guess.alt.row + '행'));
        row.appendChild(wrap);
        rows.appendChild(row);
      });
    } else {
      head.textContent = '상품 ' + products.length + '개 모두 양식과 연결됨';
      head.className = 'is-ok';
      rows.textContent = '';
    }

    /* 확신이 낮지만 자동으로 골라 둔 것 */
    var unsure = products.filter(function (n) {
      var r = state.resolved[n];
      return r && r.row && !r.confident;
    });
    var done = $('olLinkDone'), doneRows = $('olLinkDoneRows');
    var listed = products.filter(function (n) { var r = state.resolved[n]; return r && r.row; });
    if (listed.length) {
      done.hidden = false;
      $('olLinkDoneHead').textContent = '연결된 상품 ' + listed.length + '개' + (unsure.length ? ' · 확인 권장 ' + unsure.length + '개' : '');
      doneRows.textContent = '';
      listed.forEach(function (name) {
        var r = state.resolved[name];
        var line = el('div', 'link-row done' + (r.confident ? '' : ' unsure'));
        line.appendChild(el('span', 'lr-name', name));
        var pick = el('div', 'lr-pick');
        pick.appendChild(makeSelect(name));
        if (r.source === 'added') {
          pick.appendChild(el('span', 'lr-alt is-new', r.added === 'gram' ? '새 단량 행' : '새 품목 행'));
          pick.appendChild(addedEditor(name));
        } else if (!r.confident) pick.appendChild(el('span', 'lr-alt', '자동으로 골랐습니다 — 확인해 주세요'));
        line.appendChild(pick);
        doneRows.appendChild(line);
      });
    } else { done.hidden = true; }

    /* 저장된 연결 · 새로 만든 행 관리 */
    var keys = Object.keys(state.saved);
    var ak = Object.keys(state.additions.grams), bi = Object.keys(state.additions.items);
    var savedBox = $('olSaved'), savedRows = $('olSavedRows');
    if (keys.length || ak.length || bi.length) {
      savedBox.hidden = false;
      $('olSavedHead').textContent = '저장된 연결 ' + (keys.length + ak.length + bi.length) +
        '개 (다음에도 그대로 씁니다)';
      savedRows.textContent = '';
      keys.forEach(function (k) {
        var v = state.saved[k];
        var line = el('div', 'link-row saved');
        line.appendChild(el('span', 'lr-name', v.name || k));
        line.appendChild(el('span', 'lr-arrow', '→'));
        line.appendChild(el('span', 'lr-target', (v.label || '') + ' · ' + (v.baseRow != null ? v.baseRow : v.row) + '행'));
        var x = el('button', 'remove', '×');
        x.type = 'button';
        x.title = '저장된 연결 지우기';
        x.addEventListener('click', function () {
          delete state.saved[k];
          saveSaved();
          resolveAll();
          render();
        });
        line.appendChild(x);
        savedRows.appendChild(line);
      });
      ak.forEach(function (k) {
        var g = state.additions.grams[k];
        var line = el('div', 'link-row saved');
        line.appendChild(el('span', 'lr-name', g.product || k.split('|')[0]));
        line.appendChild(el('span', 'lr-arrow', '→'));
        line.appendChild(el('span', 'lr-target', g.fruit + ' 새 단량 ' + g.grams + 'g 행'));
        var x = el('button', 'remove', '×');
        x.type = 'button';
        x.title = '새 단량 행 지우기';
        x.addEventListener('click', function () {
          delete state.additions.grams[k];
          saveAdditions();
          rebuild();
        });
        line.appendChild(x);
        savedRows.appendChild(line);
      });
      bi.forEach(function (k) {
        var it = state.additions.items[k];
        var line = el('div', 'link-row saved');
        line.appendChild(el('span', 'lr-name', it.product || k.split('|')[0]));
        line.appendChild(el('span', 'lr-arrow', '→'));
        line.appendChild(el('span', 'lr-target', '새 품목 «' + it.name + '» (' + (it.unit || '') + ')'));
        var x = el('button', 'remove', '×');
        x.type = 'button';
        x.title = '새 품목 행 지우기';
        x.addEventListener('click', function () {
          delete state.additions.items[k];
          saveAdditions();
          rebuild();
        });
        line.appendChild(x);
        savedRows.appendChild(line);
      });
    } else { savedBox.hidden = true; }
  }

  /* ── 파일 목록 ───────────────────────────────────────────── */
  function renderFiles() {
    var box = $('olFiles');
    var list = [];
    ['singsing', 'barmi'].forEach(function (v) {
      state.orders[v].forEach(function (o) { list.push({ v: v, o: o }); });
    });
    box.hidden = list.length === 0;
    box.textContent = '';
    list.forEach(function (x) {
      var row = el('div', 'file');
      row.appendChild(el('span', 'badge ' + (x.v === 'barmi' ? 'deundeun' : 'allbon'), VENDOR_LABEL[x.v]));
      var name = el('span', 'fname', x.o.fileName);
      name.title = x.o.fileName;
      row.appendChild(name);
      var when = x.o.date ? (x.o.date.getMonth() + 1) + '/' + x.o.date.getDate() + ' · ' : '';
      var used = x.o.items.filter(function (it) { return it.deliveries.length; }).length;
      row.appendChild(el('span', 'meta', x.o.warn && x.o.warn.length ? x.o.warn[0] : when + used + '개 품목'));
      var rm = el('button', 'remove', '×');
      rm.type = 'button';
      rm.title = '목록에서 빼기';
      rm.addEventListener('click', function () {
        var arr = state.orders[x.v];
        var i = arr.indexOf(x.o);
        if (i >= 0) arr.splice(i, 1);
        resolveAll();
        invalidate();
        render();
      });
      row.appendChild(rm);
      box.appendChild(row);
    });
    $('olDropMainS').textContent = state.orders.singsing.length ? '발주서 ' + state.orders.singsing.length + '개' : '끌어다 놓거나 눌러서 선택';
    $('olDropMainB').textContent = state.orders.barmi.length ? '발주서 ' + state.orders.barmi.length + '개' : '끌어다 놓거나 눌러서 선택';
    $('dropS').classList.toggle('has', state.orders.singsing.length > 0);
    $('dropB').classList.toggle('has', state.orders.barmi.length > 0);
  }

  /* ── 기초재고 ────────────────────────────────────────────── */
  function renderStock() {
    var box = $('olStockBlock');
    if (!state.tpl || !allOrders().length) { box.hidden = true; return; }
    box.hidden = false;
    var body = $('olStockRows');

    var orderedRows = [];
    allProducts().forEach(function (n) {
      var r = state.resolved[n];
      if (r && r.row && orderedRows.indexOf(r.row) < 0) orderedRows.push(r.row);
    });
    orderedRows.sort(function (a, b) { return a - b; });
    var filled = Object.keys(state.stock).filter(function (k) { return Number(state.stock[k]) > 0; }).length;
    $('olStockHead').textContent = '기초재고 입력 (박스수)' + (filled ? ' · ' + filled + '개 넣음' : ' · 발주된 품목부터');

    if (body.getAttribute('data-rendered') === String(orderedRows.join(','))) {
      return;
    }
    body.setAttribute('data-rendered', String(orderedRows.join(',')));
    body.textContent = '';

    orderedRows.forEach(function (row) {
      var e = state.tpl.catalog.byRow[row];
      if (!e) return;
      body.appendChild(stockRow(row, e));
    });

    var rest = state.tpl.catalog.entries.filter(function (e) { return orderedRows.indexOf(e.row) < 0; });
    if (rest.length) {
      var more = el('details', 'ol-more');
      var sum = el('summary', null, '전체 품목 보기 (' + rest.length + '개)');
      more.appendChild(sum);
      var inner = el('div', 'stock-rows');
      more.appendChild(inner);
      var built = false;
      more.addEventListener('toggle', function () {
        if (!more.open || built) return;
        built = true;
        rest.forEach(function (e) { inner.appendChild(stockRow(e.row, e)); });
      });
      body.appendChild(more);
    }
  }

  function stockRow(row, entry) {
    var line = el('label', 'stock-row');
    line.appendChild(el('span', 'sr-name', entry.label));
    var input = document.createElement('input');
    input.type = 'number';
    input.step = 'any';
    input.min = '0';
    input.inputMode = 'decimal';
    input.className = 'sr-input';
    input.value = state.stock[row] != null ? state.stock[row] : '';
    input.addEventListener('input', function () {
      var v = input.value.trim();
      if (v === '') delete state.stock[row];
      else state.stock[row] = Number(v);
      invalidate();
    });
    line.appendChild(input);
    line.appendChild(el('span', 'sr-unit', '박스'));
    return line;
  }

  /* ── 결과 ────────────────────────────────────────────────── */
  function renderResult() {
    var box = $('olResult');
    if (!state.built) { box.hidden = true; return; }
    box.hidden = false;
    var cards = $('olCards');
    cards.textContent = '';
    state.built.files.forEach(function (f, i) {
      var card = el('div', 'card');
      var top = el('div', 'c-top');
      top.appendChild(el('span', 'tag', i === 0 ? '전체' : '요약'));
      top.appendChild(el('span', 'cnt' + '', f.note || ''));
      card.appendChild(top);
      var btn = el('button', 'dl-btn');
      btn.type = 'button';
      btn.appendChild(el('span', 'fn', f.name));
      btn.appendChild(el('span', 'ico', '↓'));
      btn.addEventListener('click', function () { download(f); });
      card.appendChild(btn);
      cards.appendChild(card);
    });

    var note = $('olNote');
    note.textContent = state.built.note || '';

    var agg = state.built.inputs.agg;
    var byRow = {}, order = [];
    agg.forEach(function (a) {
      if (!byRow[a.row]) { byRow[a.row] = { label: a.label, days: {}, total: 0, detail: [] }; order.push(a.row); }
      byRow[a.row].days[a.day] = (byRow[a.row].days[a.day] || 0) + a.total;
      byRow[a.row].total += a.total;
      byRow[a.row].detail.push(a.day + ' ' + a.customers.join(', '));
    });
    order.sort(function (a, b) { return a - b; });
    var tbody = $('olAgg').tBodies[0];
    tbody.textContent = '';
    order.forEach(function (row) {
      var d = byRow[row];
      var tr = el('tr');
      var td = el('td', 'agg-item', d.label);
      td.title = d.detail.join('\n');
      tr.appendChild(td);
      DAYS.forEach(function (day) {
        tr.appendChild(el('td', 'day', d.days[day] ? String(d.days[day]) : ''));
      });
      tr.appendChild(el('td', 'agg-sum', String(d.total)));
      tbody.appendChild(tr);
    });
    var qty = order.reduce(function (s, r) { return s + byRow[r].total; }, 0);
    $('olPvMeta').textContent = order.length + '개 품목 · ' + qty + '개';
  }

  function download(f) {
    var url = URL.createObjectURL(f.blob);
    var a = document.createElement('a');
    a.href = url;
    a.download = f.name;
    document.body.appendChild(a);
    a.click();
    a.remove();
    setTimeout(function () { URL.revokeObjectURL(url); }, 8000);
    setStatus(f.name + ' 내려받음');
  }

  /* ── 만들기 ──────────────────────────────────────────────── */
  function build() {
    if (!canBuild() || state.busy) return;
    var label = ($('olWeek').value || '').trim().replace(/\s*일주$/, '');
    if (!label) { setStatus('주차를 넣어 주세요 (예: 12/13)'); $('olWeek').focus(); return; }
    state.weekLabel = label + ' 일주';

    var orders = allOrders();
    var inputs = OL.makeInputs({
      orders: orders,
      resolved: state.resolved,
      stock: state.stock,
      weekLabel: state.weekLabel
    });

    var missing = inputs.missing;
    if (missing.length) {
      setStatus('연결하지 않은 상품이 ' + missing.length + '개 있습니다 — 그 품목은 빼고 만듭니다');
    }
    if (!Object.keys(inputs.cells).length) {
      setStatus('채울 발주가 없습니다 — 발주서를 확인해 주세요');
      return;
    }

    setBusy(true, '만드는 중…');
    var bytes = state.tpl.bytes;
    var year = (OL.weekFromOrders(orders) || {}).sunday ? OL.weekFromOrders(orders).sunday.getFullYear() : new Date().getFullYear();
    var summaryName = OL.summaryFileName(state.weekLabel, year);

    var buildOpts = { sheetXml: state.tpl.sheetXml, inserts: state.expanded ? state.expanded.inserts : [] };
    Promise.all([
      OL.buildFull(JSZip, bytes, inputs, buildOpts),
      OL.buildSummary(JSZip, bytes, inputs, buildOpts)
    ]).then(function (out) {
      var fullBytes = out[0], summ = out[1];
      state.built = {
        inputs: inputs,
        files: [
          { name: '생산개요.xlsx', blob: new Blob([fullBytes], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }), note: '전체 서식·수식' },
          { name: summaryName, blob: new Blob([summ.bytes], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }), note: '요약 ' + summ.keptRows + '줄' }
        ],
        note: '요약본은 A~R열만 값으로 남기고, 월~금 발주가 모두 0인 줄은 뺐습니다.'
      };
      renderResult();
      $('olResult').scrollIntoView({ block: 'nearest', behavior: 'smooth' });
      setStatus('생산개요 2개 파일을 만들었습니다');
    }).catch(function (e) {
      setStatus('파일을 만들지 못했습니다: ' + (e && e.message ? e.message : e));
    }).then(function () { setBusy(false); });
  }

  /* ── 화면 ────────────────────────────────────────────────── */
  function render() {
    renderFiles();
    renderLinks();
    renderStock();
    renderWeekSrc();
    $('olBuild').disabled = !canBuild() || state.busy;
    renderResult();
  }

  /* 이벤트 */
  ['S', 'B'].forEach(function (k) {
    var vendor = k === 'S' ? 'singsing' : 'barmi';
    var drop = $('drop' + k), input = $('olFile' + k);
    drop.addEventListener('click', function () { input.click(); });
    drop.addEventListener('keydown', function (e) {
      if (e.key === 'Enter' || e.key === ' ') { e.preventDefault(); input.click(); }
    });
    input.addEventListener('change', function () { addFiles(vendor, input.files); input.value = ''; });
    ['dragenter', 'dragover'].forEach(function (t) {
      drop.addEventListener(t, function (e) { e.preventDefault(); drop.classList.add('over'); });
    });
    ['dragleave', 'dragend'].forEach(function (t) { drop.addEventListener(t, function () { drop.classList.remove('over'); }); });
    drop.addEventListener('drop', function (e) {
      e.preventDefault();
      drop.classList.remove('over');
      if (e.dataTransfer && e.dataTransfer.files && e.dataTransfer.files.length) addFiles(vendor, e.dataTransfer.files);
    });
  });
  window.addEventListener('dragover', function (e) { e.preventDefault(); });
  window.addEventListener('drop', function (e) { e.preventDefault(); });

  $('olWeek').addEventListener('input', function () {
    state.weekAuto = false;
    state.weekLabel = ($('olWeek').value || '').trim().replace(/\s*일주$/, '') + ' 일주';
    renderWeekSrc();
    invalidate();
  });

  $('olBuild').addEventListener('click', build);

  $('olTplFile').addEventListener('change', function () {
    var f = $('olTplFile').files && $('olTplFile').files[0];
    if (!f) return;
    setBusy(true, '양식 여는 중…');
    var fr = new FileReader();
    fr.onload = function () {
      setTemplate(new Uint8Array(fr.result), f.name.replace(/\.xlsx$/i, ''))
        .catch(function (e) { setStatus('양식을 열지 못했습니다: ' + e.message); })
        .then(function () { setBusy(false); invalidate(); render(); });
    };
    fr.readAsArrayBuffer(f);
  });
  $('olTplReset').addEventListener('click', function () {
    $('olTplFile').value = '';
    state.tpl = null;
    state.tplBase = null;
    state.expanded = null;
    defaultTemplate().then(function () { invalidate(); render(); });
  });

  /* 탭을 열 때 양식 준비 */
  var tabsEl = $('tabs');
  if (tabsEl) {
    tabsEl.addEventListener('click', function (e) {
      var b = e.target.closest('button[data-tab]');
      if (!b || b.getAttribute('data-tab') !== 'outline') return;
      if (!state.tpl) defaultTemplate();
    });
  }
  /* 이미 2단계가 열려 있으면 준비 */
  if (!$('pane-outline').hidden) defaultTemplate();
})();
