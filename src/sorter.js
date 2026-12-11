/* 사방넷 주문내역 정렬 핵심 로직 (브라우저/Node 공용)
 * sortWorkbook(ExcelJS, arrayBuffer, {onePage}) -> Promise<Buffer|Uint8Array>
 */
(function (root) {
  "use strict";

  var CFG = {
    ROW_HEIGHT: 18,
    SORT_COLUMNS: ["옵션(수집)", "모델명"], // 엑셀에서 정렬한 순서 (나중에 한 것이 1순위)
    HEADER_KEY: "모델명",
    // 브랜드/구분 순서: 히이크(H로 시작) → 리안 오프라인 → 리안 온라인(모델명 4번째 글자가 Q) → 그 외
    HEEK_PREFIX: "H",
    RIAN_PREFIX: "R",
    ONLINE_CHAR: "Q",
    ONLINE_POS: 4,     // 모델명의 몇 번째 글자를 볼지 (1부터)
    MIN_WIDTH: 3,
    MAX_WIDTH: 60,
    MDW: 7,            // 기본 글꼴(Calibri 11) 숫자 한 글자 폭(px) = 엑셀 칸 넓이 1
    CELL_PAD_PX: 5,    // 엑셀이 칸마다 더하는 좌우 여백(px)
    SAFE_PX: 3,        // 글자가 잘리지 않도록 더하는 여유(px)
    SAFE_PER_CHAR: 0.2,  // 글자 수에 비례한 여유(px)
    // (1)번 파일과 동일한 인쇄 여백(인치)
    MARGINS: { left: 0.3937, right: 0.7087, top: 0.3937, bottom: 0, header: 0, footer: 0 },
    PAPER_A4: 9,
  };

  var WIDE = /[\u1100-\u115F\u2E80-\uA4CF\uAC00-\uD7A3\uF900-\uFAFF\uFE30-\uFE6F\uFF00-\uFF60\uFFE0-\uFFE6]/;

  function plain(v) {
    if (v === null || v === undefined) return "";
    if (typeof v === "object") {
      if (v.richText) return v.richText.map(function (t) { return t.text; }).join("");
      if (v.text !== undefined) return String(v.text);
      if (v.result !== undefined) return String(v.result);
      if (v instanceof Date) return v.toISOString();
    }
    return String(v);
  }

  // 글자 폭(px) 어림 계산 - 브라우저에서 맑은 고딕을 쓸 수 없을 때만 사용
  function heuristicPx(text, font) {
    var scale = (font.size || 10) / 10, bold = font.bold ? 1.06 : 1, w = 0;
    for (var ch of text) {
      var px;
      if (WIDE.test(ch)) px = 13.3;
      else if (/[0-9]/.test(ch)) px = 7.0;
      else if (/[A-Z]/.test(ch)) px = 8.2;
      else if (/[a-z]/.test(ch)) px = 6.9;
      else if (ch === " ") px = 3.8;
      else if (/[()\[\]]/.test(ch)) px = 4.6;
      else if (/[_]/.test(ch)) px = 6.6;
      else if (/[\/\-.,:;]/.test(ch)) px = 4.6;
      else px = 7.5;
      w += px;
    }
    return w * scale * bold;
  }

  function fontOf(cell) {
    var f = cell.font || {};
    return { name: f.name || "맑은 고딕", size: f.size || 10, bold: !!f.bold };
  }

  // 엑셀 '텍스트 오름차순': 대소문자 무시, 빈칸은 맨 뒤
  function textKey(v) {
    var s = plain(v).trim();
    return s === "" ? [1, ""] : [0, s.toLowerCase()];
  }
  function cmp(a, b) {
    var x = textKey(a), y = textKey(b);
    if (x[0] !== y[0]) return x[0] - y[0];
    return x[1] < y[1] ? -1 : x[1] > y[1] ? 1 : 0;
  }

  // 구분 순서: 0 히이크 / 1 리안 오프라인 / 2 리안 온라인 / 3 그 외
  function groupRank(model) {
    var m = plain(model).trim().toUpperCase();
    if (m === "") return 4;
    if (m.charAt(0) === CFG.HEEK_PREFIX) return 0;
    if (m.charAt(0) === CFG.RIAN_PREFIX)
      return m.charAt(CFG.ONLINE_POS - 1) === CFG.ONLINE_CHAR ? 2 : 1;
    return 3;
  }

  function colLetter(n) {
    var s = "";
    while (n > 0) { var m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); }
    return s;
  }

  function processSheet(ws, onePage, ctx) {
    var maxCol = ws.columnCount, headerRow = null, r, c;
    for (r = 1; r <= Math.min(ws.rowCount, 20) && headerRow === null; r++) {
      for (c = 1; c <= maxCol; c++) {
        if (plain(ws.getCell(r, c).value) === CFG.HEADER_KEY) { headerRow = r; break; }
      }
    }
    if (headerRow === null) throw new Error("'" + CFG.HEADER_KEY + "' 열을 찾지 못했습니다 (시트: " + ws.name + ")");

    var headers = {};
    for (c = 1; c <= maxCol; c++) headers[plain(ws.getCell(headerRow, c).value)] = c;
    var missing = CFG.SORT_COLUMNS.filter(function (n) { return !headers[n]; });
    if (missing.length) throw new Error("열을 찾지 못했습니다: " + missing.join(", ") + " (시트: " + ws.name + ")");

    // 끝의 완전히 빈 행 제외
    var last = ws.rowCount;
    function blankRow(row) {
      for (var k = 1; k <= maxCol; k++) if (plain(ws.getCell(row, k).value) !== "") return false;
      return true;
    }
    while (last > headerRow && blankRow(last)) last--;

    var rows = [];
    for (r = headerRow + 1; r <= last; r++) {
      var row = [];
      for (c = 1; c <= maxCol; c++) row.push(ws.getCell(r, c).value);
      rows.push(row);
    }

    // 옵션 → 모델명 순으로 두 번 정렬 (안정 정렬 = 엑셀과 동일한 결과)
    CFG.SORT_COLUMNS.forEach(function (name) {
      var idx = headers[name] - 1;
      rows.sort(function (a, b) { return cmp(a[idx], b[idx]); });
    });

    // 마지막으로 구분 순서(히이크 → 리안 오프라인 → 리안 온라인)로 정렬: 같은 구분 안에서는 위 순서 유지
    var mIdx = headers[CFG.HEADER_KEY] - 1;
    rows.sort(function (a, b) { return groupRank(a[mIdx]) - groupRank(b[mIdx]); });

    rows.forEach(function (row, i) {
      row.forEach(function (v, j) {
        ws.getCell(headerRow + 1 + i, j + 1).value = v;
      });
    });

    // 행 높이
    for (r = 1; r <= last; r++) ws.getRow(r).height = CFG.ROW_HEIGHT;

    // 칸 넓이: 실제 글자 폭(px)으로 재서 가장 긴 글자에 딱 맞춤
    var measure = ctx.measure || heuristicPx;
    for (c = 1; c <= maxCol; c++) {
      var maxPx = 0;
      for (r = headerRow; r <= last; r++) {
        var cell = ws.getCell(r, c), text = plain(cell.value);
        if (text === "") continue;
        var px = measure(text, fontOf(cell)) + CFG.SAFE_PX + CFG.SAFE_PER_CHAR * text.length;
        if (px > maxPx) maxPx = px;
      }
      var w = (maxPx + CFG.CELL_PAD_PX) / CFG.MDW;
      w = Math.min(Math.max(w, CFG.MIN_WIDTH), CFG.MAX_WIDTH);
      ws.getColumn(c).width = Math.round(w * 100) / 100;
      // 줄바꿈 끄기: 칸이 딱 맞을 때 마지막 단어가 아래 줄로 넘어가 잘리는 것을 방지
      for (r = headerRow; r <= last; r++) {
        var cc = ws.getCell(r, c);
        cc.alignment = Object.assign({}, cc.alignment, { wrapText: false });
      }
    }

    // 인쇄 설정: A4 가로, 가로폭 1페이지, 제목 행 반복
    ws.pageSetup = {
      orientation: "landscape",
      paperSize: CFG.PAPER_A4,
      fitToPage: true,
      fitToWidth: 1,
      fitToHeight: onePage ? 1 : 0,
      margins: CFG.MARGINS,
      printTitlesRow: headerRow + ":" + headerRow,
      printArea: "A1:" + colLetter(maxCol) + last,
    };
    var headerNames = [];
    for (c = 1; c <= maxCol; c++) headerNames.push(plain(ws.getCell(headerRow, c).value));
    return {
      count: rows.length,
      preview: { headers: headerNames, rows: rows.map(function (row) { return row.map(plain); }) },
    };
  }

  async function sortWorkbook(ExcelJS, data, opts) {
    opts = opts || {};
    var wb = new ExcelJS.Workbook();
    await wb.xlsx.load(data);
    var done = 0, firstErr = null, preview = null;
    wb.worksheets.forEach(function (ws) {
      try {
        var res = processSheet(ws, !!opts.onePage, { measure: opts.measure });
        done += res.count;
        preview = preview || res.preview;
      } catch (e) { firstErr = firstErr || e; }
    });
    if (done === 0 && firstErr) throw firstErr;
    return { buffer: await wb.xlsx.writeBuffer(), rows: done, preview: preview };
  }

  var api = { sortWorkbook: sortWorkbook, CFG: CFG, groupRank: groupRank };
  if (typeof module !== "undefined" && module.exports) module.exports = api;
  else root.SabangnetSorter = api;
})(typeof window !== "undefined" ? window : globalThis);
