// 生成封面插画 assets/cover_art.png（矢量绘制后栅格化）：node make_cover_art.js
// 画面对应论文主题：前景地铁、左侧四合院与老公房（房龄）、中部祈年殿与右侧 CBD（城区）
const path = require("path");
const sharp = require("sharp");
const o = [];
const add = (s) => o.push(s);
const rect = (x, y, w, h, f, e = "") => add(`<rect x="${x}" y="${y}" width="${w}" height="${h}" fill="${f}" ${e}/>`);
const poly = (p, f, e = "") => add(`<polygon points="${p}" fill="${f}" ${e}/>`);
const pth = (d, f, e = "") => add(`<path d="${d}" fill="${f}" ${e}/>`);
const circ = (x, y, r, f, e = "") => add(`<circle cx="${x}" cy="${y}" r="${r}" fill="${f}" ${e}/>`);
const G = 742; // 地面线

add(`<defs>
<linearGradient id="sky" x1="0" y1="0" x2="0" y2="1"><stop offset="0" stop-color="#DCE6F3"/><stop offset=".5" stop-color="#F1F4F9"/><stop offset=".85" stop-color="#FBEBDD"/></linearGradient>
<linearGradient id="gl" x1="0" y1="0" x2="1" y2="0"><stop offset="0" stop-color="#5D7AA8"/><stop offset="1" stop-color="#33517F"/></linearGradient>
<linearGradient id="gd" x1="0" y1="0" x2="1" y2="0"><stop offset="0" stop-color="#3C5A8A"/><stop offset="1" stop-color="#1F3864"/></linearGradient></defs>`);
rect(0, 0, 1600, 900, "url(#sky)");
// 太阳与云
circ(1290, 235, 92, "#F6D9A6", 'opacity=".55"'); circ(1290, 235, 64, "#EDB95A", 'opacity=".9"');
const cloud = (x, y, s, op) => add(`<g transform="translate(${x} ${y}) scale(${s})" fill="#fff" opacity="${op}"><rect x="0" y="0" width="190" height="26" rx="13"/><rect x="36" y="-20" width="104" height="30" rx="15"/><rect x="-34" y="18" width="150" height="20" rx="10"/></g>`);
cloud(1330, 285, 1, .95); cloud(1420, 90, .7, .7);
// 西山
pth("M0 610 L120 540 L230 585 L370 500 L520 575 L660 525 L800 590 L960 520 L1110 585 L1270 530 L1430 590 L1600 540 V760 H0Z", "#C9D6E8");
pth("M0 660 L160 600 L320 650 L480 590 L680 655 L860 605 L1060 660 L1250 610 L1420 655 L1600 615 V760 H0Z", "#B3C4DC");
// 远景楼群
[[330, 575, 46], [385, 545, 38], [430, 590, 54], [560, 560, 40], [612, 590, 50], [905, 555, 44], [958, 520, 40], [1010, 570, 56], [1500, 520, 46], [1552, 560, 48]].forEach(([x, y, w]) => rect(x, y, w, G - y, "#9DB2D0"));
// 窗格
const win = (x, y, w, h, cols, rows, f, gx, gy) => { const cw = (w - gx * (cols + 1)) / cols, ch = (h - gy * (rows + 1)) / rows;
  for (let r = 0; r < rows; r++) for (let c = 0; c < cols; c++) rect((x + gx + c * (cw + gx)).toFixed(1), (y + gy + r * (ch + gy)).toFixed(1), cw.toFixed(1), ch.toFixed(1), (r * 7 + c * 5) % 11 === 0 ? "#F3CF87" : f); };
// 老公房（6 层砖楼）
const slab = (x, y, w, h, c, cols) => { rect(x, y, w, h, c); rect(x - 5, y - 9, w + 10, 11, "#7F4A40"); win(x, y, w, h, cols, 6, "#F2E3D8", 11, 11); };
slab(330, 596, 176, G - 596, "#B9786A", 6); slab(526, 612, 132, G - 612, "#C58B7B", 4);
// 四合院
const roof = (x, y, w, h) => { pth(`M${x - 16} ${y + h} Q${x + 14} ${y + h - 8} ${x + 34} ${y} H${x + w - 34} Q${x + w - 14} ${y + h - 8} ${x + w + 16} ${y + h}Z`, "#5B6474"); rect(x + 28, y - 6, w - 56, 8, "#434B59");
  for (let i = x + 14; i < x + w - 6; i += 14) rect(i, y + h - 9, 5, 9, "#79828F"); };
const house = (x, y, w) => { rect(x, y + 40, w, G - y - 40, "#C9CDD4"); const n = Math.floor(w / 46), g = (w - n * 30) / (n + 1);
  for (let i = 0; i < n; i++) { const X = x + g + i * (30 + g); const door = i === (n >> 1); rect(X, y + (door ? 52 : 56), 30, door ? G - y - 52 : 28, "#A9342B"); if (!door) { rect(X + 13, y + 56, 3, 28, "#F0D9B4"); rect(X, y + 68, 30, 3, "#F0D9B4"); } else circ(X + 24, y + 80, 2.5, "#EDB95A"); } roof(x, y, w, 42); };
house(34, 640, 170); house(196, 660, 128);
// 祈年殿
const cx = 780;
[[176, 722, 20, "#E8EBF0"], [150, 704, 18, "#F6F7FA"], [126, 688, 16, "#E8EBF0"]].forEach(([w, y, h, f]) => rect(cx - w, y, 2 * w, h, f));
const tier = (y, w, bh, rw, rh) => { rect(cx - w, y, 2 * w, bh, "#B8322A"); for (let i = -w + 8; i < w - 4; i += 18) rect(cx + i, y, 5, bh, "#8E241E"); rect(cx - w, y, 2 * w, 7, "#D69A2D");
  pth(`M${cx - rw} ${y + 3} Q${cx - w * .75} ${y - rh * .3} ${cx - w * .62} ${y - rh} H${cx + w * .62} Q${cx + w * .75} ${y - rh * .3} ${cx + rw} ${y + 3}Z`, "#26477C"); rect(cx - rw, y + 1, 2 * rw, 4, "#D69A2D"); };
tier(640, 88, 50, 118, 32); tier(584, 66, 26, 94, 30); 
rect(cx - 46, 532, 92, 24, "#B8322A"); rect(cx - 46, 532, 92, 6, "#D69A2D");
pth(`M${cx - 74} 535 Q${cx - 30} 512 ${cx - 9} 472 H${cx + 9} Q${cx + 30} 512 ${cx + 74} 535Z`, "#26477C"); circ(cx, 464, 10, "#D69A2D"); rect(cx - 2, 442, 4, 14, "#D69A2D");
// CBD
rect(1062, 470, 74, G - 470, "url(#gl)"); win(1062, 470, 74, G - 470, 4, 15, "#C5D3E8", 6, 7);
pth(`M1160 ${G} C1170 620 1172 520 1156 372 H1240 C1224 520 1226 620 1236 ${G}Z`, "url(#gd)"); // 中国尊
for (let i = 0; i < 6; i++) add(`<path d="M${1164 + i * 13.6} 384 C${1174 + i * 9.6} 520 ${1174 + i * 9.8} 620 ${1168 + i * 12.4} ${G}" stroke="#8FA8CC" stroke-width="2" fill="none"/>`);
rect(1262, 432, 66, G - 432, "url(#gl)"); poly("1262,432 1328,432 1328,404", "#5D7AA8"); win(1262, 432, 66, G - 432, 4, 17, "#C5D3E8", 6, 7);
pth("M1352 742 L1364 500 L1500 520 L1496 742 L1460 742 L1464 560 L1448 610 L1384 598 L1392 742Z", "url(#gd)"); // 央视大楼意象
add(`<g stroke="#7F99C0" stroke-width="1.6" fill="none"><path d="M1362 540 L1386 598 M1362 580 L1388 660 M1358 640 L1390 720 M1364 500 L1420 604 M1410 507 L1448 610 M1455 514 L1420 604 M1500 520 L1448 610 M1410 507 L1384 598 M1464 600 L1498 650 M1462 660 L1496 710"/></g>`);
rect(1526, 480, 62, G - 480, "url(#gl)"); win(1526, 480, 62, G - 480, 4, 14, "#C5D3E8", 6, 7);
// 树
const tree = (x, y, r, f = "#6E8F7C") => { rect(x - 2.5, y, 5, 34, "#7A5B49"); circ(x, y - r * .4, r, f); circ(x - r * .7, y + r * .1, r * .7, f); circ(x + r * .7, y + r * .1, r * .7, f); };
[[18, 716, 19], [668, 718, 18], [572, 722, 15], [920, 720, 17], [962, 716, 20, "#83A28F"], [1022, 720, 17], [1345, 722, 15], [1512, 720, 16, "#83A28F"]].forEach((t) => tree(...t));
// 高架与列车
rect(0, G, 1600, 158, "#E3E9F2");
rect(0, 824, 1600, 20, "#8C9AB0"); rect(0, 844, 1600, 8, "#73829B");
for (let x = 60; x < 1600; x += 210) { pth(`M${x} 852 H${x + 66} L${x + 48} 872 V900 H${x + 18} V872Z`, "#A3AFC2"); }
const car = (x, w, head) => {
  if (head) pth(`M${x} 752 H${x + w - 54} Q${x + w - 12} 754 ${x + w} 802 V816 H${x}Z`, "#F8F9FB"); else rect(x, 752, w, 64, "#F8F9FB", 'rx="5"');
  if (head) { pth(`M${x + w - 52} 762 Q${x + w - 24} 764 ${x + w - 13} 790 H${x + w - 52}Z`, "#1F3864"); rect(x, 797, w - 1, 9, "#B8322A"); circ(x + w - 9, 811, 3.5, "#EDB95A"); } else rect(x, 797, w, 9, "#B8322A");
  const end = head ? w - 70 : w - 10; const n = Math.floor(end / 62);
  for (let i = 0; i < n; i++) { const X = x + 12 + i * ((end - 6) / n); if (i % 3 === 1) { rect(X, 760, 34, 54, "#DDE3EC", 'rx="2"'); rect(X + 4, 765, 11, 24, "#33517F"); rect(X + 19, 765, 11, 24, "#33517F"); } else rect(X, 765, 40, 24, "#33517F", 'rx="3"'); }
  for (const d of [30, 58, w - 88, w - 60]) circ(x + d, 819, 7, "#434B59");
};
car(-90, 330); car(246, 330); car(582, 330); car(918, 350, true);
[[242, 0], [578, 0], [914, 0]].forEach(([x]) => rect(x - 4, 762, 10, 48, "#5B6474"));

const svg = `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 1600 900" width="2560" height="1440">${o.join("")}</svg>`;
sharp(Buffer.from(svg)).png({ palette: true, quality: 95 }).toFile(path.join(__dirname, "assets", "cover_art.png")).then((i) => console.log(i.width, i.height, i.size));
