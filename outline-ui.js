/* outline-ui.js — 2단계 '생산개요 제작' 화면 (파일 읽기 · 매칭 · 기초재고 · 다운로드) */
(function () {
  'use strict';

  var XLSX = window.XLSX;
  var OL = window.FOOutline;
  var JSZip = window.JSZip;

  var TPL_URL = 'assets/outline-template.xlsx';
  var SAVE_KEY = 'fruit-helper.outline.mappings.v1';
  var VENDOR_LABEL = { singsing: '싱싱플러스', barmi: '바르미' };
  var DAYS = OL.DAYS;

  var $ = function (id) { return document.getElementById(id); };
  var state = {
    orders: { singsing: [], barmi: [] },
    tpl: null,            // { bytes, catalog, sst, label }
    resolved: {},
    stock: {},
    weekLabel: '',
    weekAuto: true,
    saved: loadSaved(),
    built: null,
    busy: false
  };

  /* ── 저장된 연결 ─────────────────────────────────────────── */
  function loadSaved() {
    try {
      var raw = localStorage.getItem(SAVE_KEY);
      return raw ? JSON.parse(raw) : {};
    } catch (e) { return {}; }
  }
  function saveSaved() {
    try { localStorage.setItem(SAVE_KEY, JSON.stringify(state.saved)); } catch (e) { /* 무시 */ }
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
          var sst = OL.parseSharedStrings(sstXml);
          var model = OL.parseSheet(sheetXml);
          var cat = OL.buildCatalog(model, sst);
          state.tpl = { bytes: bytes, catalog: cat, sst: sst, label: label };
          $('olTplName').textContent = label + ' · 품목 ' + cat.entries.length + '개';
          resolveAll();
          render();
          return state.tpl;
        });
      });
    });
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
    state.resolved = OL.resolveProducts(allProducts(), state.tpl.catalog, state.saved);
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

  function makeSelect(name, currentRow) {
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
      var o = el('option', null, e.label + ' · ' + e.row + '행');
      o.value = String(e.row);
      (groups[e.section] || groups['기타']).appendChild(o);
    });
    ['신선', '냉동', '기타'].forEach(function (k) {
      if (groups[k].children.length) sel.appendChild(groups[k]);
    });
    sel.value = currentRow ? String(currentRow) : '';
    sel.addEventListener('change', function () {
      var row = sel.value ? parseInt(sel.value, 10) : null;
      var key = OL.mapKey(name);
      if (row) {
        var entry = state.tpl.catalog.byRow[row];
        state.saved[key] = { row: row, label: entry ? entry.label : String(row), name: name };
      } else {
        delete state.saved[key];
      }
      saveSaved();
      resolveAll();
      render();
    });
    return sel;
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
        wrap.appendChild(makeSelect(name, guess && guess.row ? guess.row : ''));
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
        pick.appendChild(makeSelect(name, r.row));
        if (!r.confident) pick.appendChild(el('span', 'lr-alt', '자동으로 골랐습니다 — 확인해 주세요'));
        line.appendChild(pick);
        doneRows.appendChild(line);
      });
    } else { done.hidden = true; }

    /* 저장된 연결 관리 */
    var keys = Object.keys(state.saved);
    var savedBox = $('olSaved'), savedRows = $('olSavedRows');
    if (keys.length) {
      savedBox.hidden = false;
      $('olSavedHead').textContent = '저장된 연결 ' + keys.length + '개 (다음에도 그대로 씁니다)';
      savedRows.textContent = '';
      keys.forEach(function (k) {
        var v = state.saved[k];
        var line = el('div', 'link-row saved');
        line.appendChild(el('span', 'lr-name', v.name || k));
        line.appendChild(el('span', 'lr-arrow', '→'));
        line.appendChild(el('span', 'lr-target', (v.label || '') + ' · ' + v.row + '행'));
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

    Promise.all([
      OL.buildFull(JSZip, bytes, inputs),
      OL.buildSummary(JSZip, bytes, inputs)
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
