/* app.js — 화면 조작 (파일 읽기 · 변환 · 미리보기 · 다운로드) */
(function () {
  'use strict';

  var XLSX = window.XLSX;
  var FOH = window.FOH;
  var WB = window.FOHWorkbook;

  var DEST_LABEL = { garak: '가락', gangseo: '강서' };
  var KIND_LABEL = { allbon: '올본', deundeun: '든든' };

  var state = { entries: [], results: null, dest: 'garak' };

  var $ = function (id) { return document.getElementById(id); };
  var dropzone = $('dropzone'), fileInput = $('fileInput'), filesEl = $('files'),
      convertBtn = $('convertBtn'), resultEl = $('result'), cardsEl = $('cards'),
      segEl = $('seg'), pvMeta = $('pvMeta'), statusEl = $('status'),
      warnEl = $('warn'), warnHead = $('warnHead'), warnList = $('warnList'),
      tableEl = $('preview'), thead = tableEl.tHead, tbody = tableEl.tBodies[0];

  /* ── 파일 읽기 ──────────────────────────────────────────── */
  function readWorkbook(file) {
    return new Promise(function (resolve, reject) {
      var fr = new FileReader();
      fr.onload = function () {
        try {
          resolve(WB.readWorkbookAoa(XLSX, FOH, new Uint8Array(fr.result)));
        } catch (e) { reject(e); }
      };
      fr.onerror = function () { reject(fr.error || new Error('파일을 읽지 못했습니다')); };
      fr.readAsArrayBuffer(file);
    });
  }

  function addFiles(fileList) {
    var files = Array.prototype.slice.call(fileList || []).filter(function (f) {
      return /\.(xls|xlsx|xlsm)$/i.test(f.name);
    });
    var skipped = (fileList ? fileList.length : 0) - files.length;
    if (!files.length) {
      setStatus('엑셀 파일(.xls, .xlsx)만 넣을 수 있습니다.');
      return;
    }

    var idx = 0;
    setStatus('읽는 중…');
    (function next() {
      if (idx >= files.length) {
        state.results = null;
        render();
        setStatus(skipped ? '엑셀이 아닌 파일 ' + skipped + '개는 건너뛰었습니다.' : '');
        return;
      }
      var f = files[idx++];
      var dup = state.entries.some(function (e) { return e.fileName === f.name && e.size === f.size; });
      if (dup) { next(); return; }
      readWorkbook(f).then(function (got) {
        var parsed = FOH.parseSheet(got.aoa, f.name);
        parsed.size = f.size;
        parsed.sheet = got.sheet;
        if (!parsed.kind) parsed.error = '올본/든든 머리글을 찾지 못함';
        state.entries.push(parsed);
        next();
      }).catch(function () {
        state.entries.push({
          fileName: f.name, kind: null, orders: [], warnings: [], size: f.size,
          error: '파일을 열지 못함'
        });
        next();
      });
    })();
  }

  /* ── 화면 ───────────────────────────────────────────────── */
  function setStatus(text) {
    statusEl.textContent = text || '';
  }

  function el(tag, cls, text) {
    var n = document.createElement(tag);
    if (cls) n.className = cls;
    if (text != null) n.textContent = text;
    return n;
  }

  function renderFiles() {
    filesEl.hidden = state.entries.length === 0;
    dropzone.classList.toggle('compact', state.entries.length > 0);
    filesEl.textContent = '';
    state.entries.forEach(function (e, i) {
      var row = el('div', 'file');
      row.appendChild(el('span', 'badge ' + (e.kind || 'unknown'), e.kind ? KIND_LABEL[e.kind] : '판별 불가'));
      var name = el('span', 'fname', e.fileName);
      name.title = e.fileName;
      row.appendChild(name);
      var meta = e.error ? e.error : e.orders.length + '건';
      var metaEl = el('span', 'meta', meta);
      metaEl.title = e.sheet ? '시트: ' + e.sheet : '';
      row.appendChild(metaEl);
      var x = el('button', 'remove', '×');
      x.type = 'button';
      x.title = '목록에서 빼기';
      x.addEventListener('click', function () {
        state.entries.splice(i, 1);
        state.results = null;
        render();
      });
      row.appendChild(x);
      filesEl.appendChild(row);
    });
  }

  function render() {
    renderFiles();
    var usable = state.entries.filter(function (e) { return !!e.kind; });
    convertBtn.disabled = usable.length === 0;
    if (state.results) renderResult();
    else { resultEl.hidden = true; }
  }

  function convert() {
    var batches = state.entries.filter(function (e) { return !!e.kind; });
    if (!batches.length) return;
    state.results = FOH.convertAll(batches);
    state.dest = state.results.garak.rows.length ? 'garak' : 'gangseo';
    renderResult();
    resultEl.scrollIntoView({ block: 'nearest', behavior: 'smooth' });
  }

  function renderResult() {
    resultEl.hidden = false;
    renderCards();
    renderWarnings();
    renderPreview();
    var r = state.results;
    var un = r.warnings.filter(function (w) { return /좌표/.test(w.message); }).length;
    var n = r.garak.rows.length + r.gangseo.rows.length;
    setStatus(n + '건 변환' + (un ? ' · 미분류 ' + un + '건 제외' : ''));
  }

  function renderWarnings() {
    var list = state.results.warnings || [];
    warnEl.hidden = list.length === 0;
    warnList.textContent = '';
    if (!list.length) return;
    warnHead.textContent = '확인이 필요한 행 ' + list.length + '건';
    list.forEach(function (w) {
      var where = w.row ? w.file + ' ' + w.row + '행' : w.file;
      var detail = w.message + (w.coord ? ' (' + w.coord + ')' : '');
      warnList.appendChild(el('li', null, where + ' · ' + detail));
    });
  }

  function renderCards() {
    cardsEl.textContent = '';
    ['garak', 'gangseo'].forEach(function (k) {
      var d = state.results[k];
      var card = el('div', 'card' + (d.rows.length ? '' : ' is-empty'));
      var top = el('div', 'c-top');
      top.appendChild(el('span', 'tag', DEST_LABEL[k]));
      var cnt = el('span', 'cnt');
      cnt.appendChild(el('b', null, String(d.rows.length)));
      cnt.appendChild(el('span', 'unit', '건'));
      top.appendChild(cnt);
      card.appendChild(top);

      var btn = el('button', 'dl-btn');
      btn.type = 'button';
      btn.disabled = d.rows.length === 0;
      btn.title = '전산업로드양식(비고)_' + DEST_LABEL[k] + '.xls';
      btn.appendChild(el('span', 'fn', '전산업로드양식(비고)_' + DEST_LABEL[k] + '.xls'));
      btn.appendChild(el('span', 'ico', '↓'));
      btn.addEventListener('click', function () { download(k); });
      card.appendChild(btn);
      cardsEl.appendChild(card);
    });
  }

  function weekdayNum(v) {
    return typeof v === 'number' ? (Number.isInteger(v) ? String(v) : v.toFixed(1)) : String(v);
  }

  function renderPreview() {
    var d = state.results[state.dest];

    Array.prototype.forEach.call(segEl.children, function (b) {
      b.classList.toggle('is-active', b.getAttribute('data-key') === state.dest);
    });

    thead.textContent = '';
    var htr = el('tr');
    FOH.UPLOAD_HEADERS.forEach(function (h, i) {
      var th = el('th', i === 0 ? 'no' : (i >= 4 && i <= 10 ? 'day' : (i === 12 ? 'vendor' : (i === 13 ? 'note' : null))), h);
      htr.appendChild(th);
    });
    thead.appendChild(htr);

    tbody.textContent = '';
    var frag = document.createDocumentFragment();
    d.rows.forEach(function (row) {
      var tr = el('tr');
      row.cells.forEach(function (v, i) {
        var td = el('td', i === 0 ? 'no' : (i >= 4 && i <= 10 ? 'day' : null));
        if (v === null || v === undefined || v === '') {
          td.className += ' blank';
        } else if (i === 0) {
          td.textContent = String(v);
        } else if (i >= 4 && i <= 10) {
          td.textContent = weekdayNum(v);
        } else {
          td.textContent = String(v);
          if (i === 1) td.title = String(v);
          if (i === 12) td.title = String(v);
          if (i === 13) td.title = String(v);
        }
        tr.appendChild(td);
      });
      frag.appendChild(tr);
    });
    tbody.appendChild(frag);

    var range = FOH.dateRange(d.dates);
    var parts = [d.rows.length + '행'];
    if (range) {
      var p = function (x) { return (x.m < 10 ? '0' + x.m : x.m) + '.' + (x.d < 10 ? '0' + x.d : x.d); };
      var same = range.from.y === range.to.y && range.from.m === range.to.m && range.from.d === range.to.d;
      parts.push(range.from.y + '.' + p(range.from) +
        (same ? '' : ' ~ ' + (range.from.y === range.to.y ? '' : range.to.y + '.') + p(range.to)));
    }
    pvMeta.textContent = parts.join(' · ');
  }

  /* ── 다운로드 ───────────────────────────────────────────── */
  function buildWorkbook(dest) {
    var d = state.results[dest];
    return WB.buildXls(XLSX, FOH.UPLOAD_HEADERS, d.rows.map(function (r) { return r.cells.slice(); }));
  }

  function download(dest) {
    if (!state.results || !state.results[dest].rows.length) return;
    var name = '전산업로드양식(비고)_' + DEST_LABEL[dest] + '.xls';
    try {
      var buf = buildWorkbook(dest);
      var blob = new Blob([buf], { type: 'application/vnd.ms-excel' });
      var url = URL.createObjectURL(blob);
      var a = document.createElement('a');
      a.href = url;
      a.download = name;
      document.body.appendChild(a);
      a.click();
      a.remove();
      setTimeout(function () { URL.revokeObjectURL(url); }, 5000);
      setStatus(state.results[dest].rows.length + '건 · ' + name + ' 내려받음');
    } catch (e) {
      setStatus('파일을 만들지 못했습니다: ' + (e && e.message ? e.message : e));
    }
  }

  /* ── 이벤트 ─────────────────────────────────────────────── */
  dropzone.addEventListener('click', function () { fileInput.click(); });
  dropzone.addEventListener('keydown', function (e) {
    if (e.key === 'Enter' || e.key === ' ') { e.preventDefault(); fileInput.click(); }
  });
  fileInput.addEventListener('change', function () {
    addFiles(fileInput.files);
    fileInput.value = '';
  });
  ['dragenter', 'dragover'].forEach(function (t) {
    dropzone.addEventListener(t, function (e) { e.preventDefault(); dropzone.classList.add('over'); });
  });
  ['dragleave', 'dragend'].forEach(function (t) {
    dropzone.addEventListener(t, function () { dropzone.classList.remove('over'); });
  });
  window.addEventListener('dragover', function (e) { e.preventDefault(); });
  window.addEventListener('drop', function (e) {
    e.preventDefault();
    dropzone.classList.remove('over');
    if (e.dataTransfer && e.dataTransfer.files && e.dataTransfer.files.length) addFiles(e.dataTransfer.files);
  });

  convertBtn.addEventListener('click', convert);

  segEl.addEventListener('click', function (e) {
    var b = e.target.closest('button[data-key]');
    if (!b) return;
    state.dest = b.getAttribute('data-key');
    renderPreview();
  });

  // 탭
  $('tabs').addEventListener('click', function (e) {
    var b = e.target.closest('button[data-tab]');
    if (!b) return;
    var tab = b.getAttribute('data-tab');
    Array.prototype.forEach.call($('tabs').children, function (x) {
      x.classList.toggle('is-active', x === b);
    });
    $('pane-upload').hidden = tab !== 'upload';
    $('pane-outline').hidden = tab !== 'outline';
  });

  render();
})();
