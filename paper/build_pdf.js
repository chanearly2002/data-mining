// 用法：node build_pdf.js paper.html paper.pdf
// paper.html 由 pandoc 生成，并通过 paged_header.html 引入 Paged.js。Paged.js 需要用 HTTP 读取样式表，
// 所以这里在本地起一个只读的静态服务器（仓库根目录），等分页完成后按 CSS 页面尺寸打印。
const { chromium } = require("playwright");
const http = require("http");
const fs = require("fs");
const path = require("path");

const ROOT = path.resolve(__dirname, "..");
const TYPES = { ".html": "text/html; charset=utf-8", ".css": "text/css", ".js": "text/javascript", ".png": "image/png", ".svg": "image/svg+xml" };

(async () => {
  const [src, out] = process.argv.slice(2);
  const server = http.createServer((req, res) => {
    const p = path.normalize(path.join(ROOT, decodeURIComponent(req.url.split("?")[0])));
    if (!p.startsWith(ROOT) || !fs.existsSync(p) || fs.statSync(p).isDirectory()) { res.writeHead(404); return res.end(); }
    res.writeHead(200, { "Content-Type": TYPES[path.extname(p)] || "application/octet-stream" });
    fs.createReadStream(p).pipe(res);
  }).listen(0, "127.0.0.1");
  await new Promise((r) => server.once("listening", r));
  const url = `http://127.0.0.1:${server.address().port}/` + path.relative(ROOT, path.resolve(src)).split(path.sep).join("/");

  const browser = await chromium.launch();
  const page = await browser.newPage();
  page.on("pageerror", (e) => console.error("page error:", e.message));
  await page.goto(url, { waitUntil: "load" });
  await page.waitForFunction(() => window.__pagedDone === true, null, { timeout: 180000 });
  const n = await page.evaluate(() => document.querySelectorAll(".pagedjs_page").length);
  await page.pdf({ path: out, preferCSSPageSize: true, printBackground: true });
  console.log(`wrote ${out} (${n} pages)`);
  await browser.close();
  server.close();
})();
