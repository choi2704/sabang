// 사용법: node build.js  → index.html 생성 (exceljs 와 sorter.js 를 안에 포함해 인터넷 없이도 동작)
const fs = require("fs");
const path = require("path");
const read = (p) => fs.readFileSync(p, "utf8");
const exceljs = read(require.resolve("exceljs/dist/exceljs.min.js")).replace(/<\/script/gi, "<\\/script");
const sorter = read(path.join(__dirname, "src", "sorter.js")).replace(/<\/script/gi, "<\\/script");
const html = read(path.join(__dirname, "src", "template.html"))
  .replace("/*__EXCELJS__*/", () => exceljs)
  .replace("/*__SORTER__*/", () => sorter);
fs.writeFileSync(path.join(__dirname, "index.html"), html);
console.log("index.html 생성 완료 (" + Math.round(html.length / 1024) + " KB)");
