// 用法：node build_pdf.js paper.html paper.pdf
const { chromium } = require("playwright");
const path = require("path");
(async () => {
  const [src, out] = process.argv.slice(2);
  const browser = await chromium.launch();
  const page = await browser.newPage();
  await page.goto("file://" + path.resolve(src), { waitUntil: "networkidle" });
  await page.pdf({
    path: out, format: "A4", printBackground: true, displayHeaderFooter: true,
    headerTemplate: "<div></div>",
    footerTemplate: '<div style="font-size:8pt;width:100%;text-align:center;color:#888;"><span class="pageNumber"></span></div>',
    margin: { top: "20mm", bottom: "20mm", left: "19mm", right: "19mm" },
  });
  await browser.close();
})();
