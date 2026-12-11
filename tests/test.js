// 사용법: node tests/test.js 입력.xlsx [기준(수작업).xlsx]
const path = require("path");
const ExcelJS = require("exceljs");
const { sortWorkbook, groupRank } = require("../src/sorter.js");
const fs = require("fs");

(async () => {
  const [inp, ref] = process.argv.slice(2);
  const { buffer, rows } = await sortWorkbook(ExcelJS, fs.readFileSync(inp), {});
  const out = new ExcelJS.Workbook();
  await out.xlsx.load(buffer);
  const ws = out.worksheets[0];
  console.log("rows", rows, "| heights ok:", [...Array(ws.rowCount)].every((_, i) => ws.getRow(i + 1).height === 18));
  console.log("widths", ws.columns.map(c => c.width));
  console.log("pageSetup", JSON.stringify(ws.pageSetup));
  const models = []; for (let r = 2; r <= ws.rowCount; r++) models.push(ws.getCell(r, 5).value);
  const ranks = models.map(groupRank);
  console.log("구분 순서 올바름:", ranks.every((v, i) => i === 0 || ranks[i - 1] <= v), "| 구분별 건수(히이크/리안오프라인/리안온라인/그외):", [0,1,2,3].map(k => ranks.filter(x => x === k).length).join("/"));
  if (ref) {
    const rb = new ExcelJS.Workbook();
    await rb.xlsx.load(fs.readFileSync(ref));
    const w2 = rb.worksheets[0];
    let diff = 0;
    for (let r = 1; r <= w2.rowCount; r++)
      for (let c = 1; c <= 7; c++)
        if (String(ws.getCell(r, c).value) !== String(w2.getCell(r, c).value)) { diff++; if (diff < 5) console.log("diff", r, c, ws.getCell(r, c).value, w2.getCell(r, c).value); }
    console.log("기준 파일과 다른 칸 수:", diff);
    const c = ws.getCell("A1"), d = ws.getCell("A2");
    console.log("style A1", c.font.name, c.fill.fgColor && c.fill.fgColor.argb, "| A2 border", d.border.left && d.border.left.style, d.numFmt);
  }
  fs.writeFileSync("/tmp/web_out.xlsx", buffer);
})().catch(e => { console.error("ERR", e); process.exit(1); });
