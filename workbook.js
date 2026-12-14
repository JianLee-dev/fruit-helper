/* workbook.js — 엑셀 읽기/쓰기 (SheetJS 호출부 한곳에 모음)
 * 브라우저에서는 window.FOHWorkbook, Node 에서는 module.exports.
 */
(function (root, factory) {
  var api = factory();
  if (typeof module === 'object' && module.exports) module.exports = api;
  else root.FOHWorkbook = api;
})(typeof globalThis !== 'undefined' ? globalThis : this, function () {
  'use strict';

  var COL_WIDTHS = [
    { wch: 5 }, { wch: 30 }, { wch: 14 }, { wch: 6 },
    { wch: 6 }, { wch: 6 }, { wch: 6 }, { wch: 6 }, { wch: 6 }, { wch: 6 }, { wch: 6 },
    { wch: 8 }, { wch: 34 }, { wch: 30 }
  ];

  // 워크북 → { sheet, aoa }. 머리글이 인식되는 시트를 고른다.
  function readWorkbookAoa(XLSX, FOH, data) {
    var wb = XLSX.read(data, { type: 'array', cellDates: false, raw: true });
    var i, aoa;
    for (i = 0; i < wb.SheetNames.length; i++) {
      aoa = XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[i]], {
        header: 1, raw: true, defval: null, blankrows: true
      });
      if (aoa.length && FOH.detectSheet(aoa)) return { sheet: wb.SheetNames[i], aoa: aoa, names: wb.SheetNames };
    }
    aoa = XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]], {
      header: 1, raw: true, defval: null, blankrows: true
    });
    return { sheet: wb.SheetNames[0], aoa: aoa, names: wb.SheetNames };
  }

  // 업로드 양식(.xls, BIFF8) 바이트 만들기. Sheet1/Sheet2/Sheet3 3개 시트.
  function buildXls(XLSX, headers, rows) {
    var aoa = [headers].concat(rows);
    var ws = XLSX.utils.aoa_to_sheet(aoa);
    ws['!cols'] = COL_WIDTHS;
    var wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, 'Sheet1');
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([[]]), 'Sheet2');
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([[]]), 'Sheet3');
    return XLSX.write(wb, { bookType: 'xls', type: 'array' });
  }

  return { readWorkbookAoa: readWorkbookAoa, buildXls: buildXls, COL_WIDTHS: COL_WIDTHS };
});
