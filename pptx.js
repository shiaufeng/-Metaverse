// 匯出專業版商業計畫書 PPT（使用 PptxGenJS，於瀏覽器端產生 .pptx）
import { SECS, parseBlocks, BULLET, hasContent } from './content.js';

const NAVY = '0B1F4B', NAVY2 = '2B4185', ACC = 'E0115F', PINK = 'FF8DB4', INK = '1A2340', MUTE = '6B7591', PALE = 'EEF1F8', LINE = 'D5DBEA', SOFT = 'C9D4F2';
const F = 'Microsoft JhengHei', NF = 'Arial';
const W = 13.333, H = 7.5, MX = 0.6, CW = W - 2 * MX;
const BODY_Y = 1.5, BODY_H = 5.25, FS = 16, LH = 0.31, CAP = Math.floor(BODY_H / LH);

const units = (s) => { let u = 0; for (const ch of s) u += /[\x00-\x7F]/.test(ch) ? 0.55 : 1; return u; };
const cpl = (w) => Math.floor((w * 72) / FS * 0.96);
const lineCount = (s, w) => Math.max(1, Math.ceil(units(s) / cpl(w)));
function cutAt(s, maxU) { let u = 0, i = 0; const arr = [...s]; for (; i < arr.length; i++) { u += /[\x00-\x7F]/.test(arr[i]) ? 0.55 : 1; if (u > maxU) break; } return [arr.slice(0, i).join(''), arr.slice(i).join('')]; }
const b64 = (d) => String(d).replace(/^data:/, '');

function fitBox(img, x, y, w, h) {
  const iw0 = img.w || 1600, ih0 = img.h || 900;
  const r = Math.min(w / iw0, h / ih0);
  const iw = iw0 * r, ih = ih0 * r;
  return { x: x + (w - iw) / 2, y: y + (h - ih) / 2, w: iw, h: ih };
}
function placeImage(s, img, x, y, w, h) {
  const cap = (img.caption || '').trim();
  const bh = cap ? h - 0.42 : h;
  s.addShape('rect', { x, y, w, h: bh, fill: { color: PALE }, line: { color: PALE } });
  s.addImage({ data: b64(img.data), ...fitBox(img, x + 0.08, y + 0.08, w - 0.16, bh - 0.16) });
  if (cap) s.addText(cap, { x, y: y + bh + 0.04, w, h: 0.36, fontFace: F, fontSize: 11, color: MUTE, align: 'center', valign: 'top' });
}

// 把段落／表格分頁：每頁由多個區塊（文字、表格）上下堆疊
const ROW_H = 0.4, TB_GAP = 0.25;
function paginate(blocks, firstW) {
  const pages = [];
  let pg = null, used = 0;
  const newPage = () => { pg = { w: pages.length === 0 ? firstW : CW, first: pages.length === 0, parts: [] }; pages.push(pg); used = 0; };
  const textPart = () => { let t = pg.parts[pg.parts.length - 1]; if (!t || t.type !== 'text') { t = { type: 'text', items: [], lines: 0 }; pg.parts.push(t); } return t; };
  newPage();
  for (const b of blocks) {
    if (b.type === 'table') {
      const [head, ...body] = b.rows;
      let i = 0;
      do {
        let fit = Math.floor(((CAP - used) * LH - TB_GAP) / ROW_H) - 1;
        if (fit < 2 && pg.parts.length) { newPage(); fit = Math.floor((CAP * LH - TB_GAP) / ROW_H) - 1; }
        const chunk = body.slice(i, i + fit);
        pg.parts.push({ type: 'table', rows: [head, ...chunk] });
        used += ((chunk.length + 1) * ROW_H + TB_GAP) / LH;
        i += chunk.length;
        if (i < body.length) newPage();
      } while (i < body.length);
      continue;
    }
    b.lines.forEach((raw, li) => {
      const bullet = BULLET.test(raw);
      let text = raw.replace(BULLET, '').trimEnd();
      let gap = li === 0;
      while (true) {
        const ind = bullet ? 0.35 : 0;
        const extra = gap && used > 0 ? 0.4 : 0;
        const need = lineCount(text, pg.w - ind) + extra;
        const rem = CAP - used;
        if (need <= rem) { const t = textPart(); t.items.push({ text, bullet, gap: extra > 0 }); t.lines += need; used += need; break; }
        if (rem - extra >= 2) {
          const [a, rest] = cutAt(text, Math.floor(rem - extra) * cpl(pg.w - ind));
          const t = textPart(); t.items.push({ text: a, bullet, gap: extra > 0 }); t.lines += rem; 
          text = bullet ? rest.trimStart() : rest; gap = false;
        }
        newPage();
      }
    });
  }
  return pages.filter((p) => p.parts.length);
}

export async function exportPptx({ course, groupName, plan, members, images, fileName }) {
  const P = window.PptxGenJS;
  if (!P) throw new Error('PPT 元件尚未載入，請稍候再試');
  const pptx = new P();
  pptx.layout = 'LAYOUT_WIDE';
  pptx.title = `${plan.project || groupName} 商業計畫書`;
  pptx.author = groupName;
  pptx.company = course.title;
  pptx.theme = { headFontFace: F, bodyFontFace: F };

  pptx.defineSlideMaster({
    title: 'C',
    background: { color: 'FFFFFF' },
    objects: [
      { rect: { x: 0, y: 0, w: W, h: 0.1, fill: { color: NAVY } } },
      { rect: { x: 0, y: 0.1, w: 1.6, h: 0.04, fill: { color: ACC } } },
      { line: { x: MX, y: 6.95, w: CW, h: 0, line: { color: LINE, width: 0.75 } } },
      { text: { text: `${course.title}｜${plan.project || groupName}`, options: { x: MX, y: 7.0, w: 9, h: 0.3, fontFace: F, fontSize: 9, color: MUTE } } },
    ],
    slideNumber: { x: W - MX - 0.8, y: 7.0, w: 0.8, h: 0.3, fontFace: NF, fontSize: 9, color: MUTE, align: 'right' },
  });

  const imgsOf = (k) => images.filter((i) => i.sec === k && i.data).sort((a, b) => (a.order || 0) - (b.order || 0));
  const title = plan.project || groupName;
  const today = new Date();
  const dateStr = `${today.getFullYear()} 年 ${today.getMonth() + 1} 月 ${today.getDate()} 日`;

  // ---------- 封面 ----------
  let s = pptx.addSlide();
  s.background = { color: NAVY };
  const cov = imgsOf('cover')[0];
  if (cov) {
    s.addShape('rect', { x: 7.05, y: 0, w: W - 7.05, h: H, fill: { color: '0F2A62' }, line: { color: '0F2A62' } });
    s.addImage({ data: b64(cov.data), ...fitBox(cov, 7.45, 0.7, W - 7.45 - 0.45, H - 1.4) });
  } else {
    s.addShape('ellipse', { x: 7.6, y: 0.2, w: 7.1, h: 7.1, fill: { color: NAVY, transparency: 100 }, line: { color: NAVY2, width: 1.25 } });
    s.addShape('ellipse', { x: 8.75, y: 1.35, w: 4.8, h: 4.8, fill: { color: NAVY, transparency: 100 }, line: { color: NAVY2, width: 1.25 } });
    s.addShape('ellipse', { x: 9.9, y: 2.5, w: 2.5, h: 2.5, fill: { color: NAVY2, transparency: 40 }, line: { color: NAVY2, width: 1 } });
    s.addShape('ellipse', { x: 12.05, y: 1.55, w: 0.32, h: 0.32, fill: { color: ACC }, line: { color: ACC } });
    s.addShape('ellipse', { x: 8.62, y: 4.95, w: 0.2, h: 0.2, fill: { color: SOFT }, line: { color: SOFT } });
  }
  const tw = cov ? 6.1 : 7.6;
  s.addText(`${course.title}　${course.subtitle}`, { x: MX + 0.1, y: 1.15, w: tw, h: 0.4, fontFace: F, fontSize: 14, bold: true, color: PINK, charSpacing: 1 });
  s.addText(title, { x: MX + 0.1, y: 1.65, w: tw, h: 1.75, fontFace: F, fontSize: (u => u <= 8 ? 44 : u <= 11.5 ? 38 : u <= 18 ? 32 : 28)(units(title)), bold: true, color: 'FFFFFF', valign: 'top', lineSpacingMultiple: 1.05 });
  if (plan.slogan) s.addText(plan.slogan, { x: MX + 0.1, y: 3.45, w: tw, h: 0.9, fontFace: F, fontSize: 18, color: SOFT, valign: 'top' });
  s.addShape('rect', { x: MX + 0.1, y: 4.55, w: 0.8, h: 0.06, fill: { color: ACC }, line: { color: ACC } });
  s.addText([{ text: '組別　', options: { color: SOFT } }, { text: groupName, options: { color: 'FFFFFF', bold: true } }], { x: MX + 0.1, y: 4.8, w: tw, h: 0.4, fontFace: F, fontSize: 14 });
  if (members.length) s.addText([{ text: '成員　', options: { color: SOFT } }, { text: members.join('、'), options: { color: 'FFFFFF' } }], { x: MX + 0.1, y: 5.25, w: tw, h: 0.9, fontFace: F, fontSize: 13, valign: 'top' });
  s.addText(dateStr, { x: MX + 0.1, y: 6.65, w: tw, h: 0.35, fontFace: F, fontSize: 11, color: SOFT });

  // ---------- 目錄 ----------
  s = pptx.addSlide({ masterName: 'C' });
  header(s, '', '目錄', 'CONTENTS');
  SECS.forEach((sec, i) => {
    const col = i < 7 ? 0 : 1, row = i < 7 ? i : i - 7;
    const x = MX + 0.1 + col * 6.2, y = 1.6 + row * 0.72;
    const on = hasContent(plan, sec.k);
    s.addText(String(i + 1).padStart(2, '0'), { x, y, w: 0.8, h: 0.5, fontFace: NF, fontSize: 22, bold: true, color: on ? ACC : LINE, valign: 'middle' });
    s.addText([{ text: sec.t, options: { fontSize: 16, color: on ? INK : MUTE, bold: on } }, { text: '　' + sec.en, options: { fontSize: 10, color: MUTE } }], { x: x + 0.85, y, w: 5.2, h: 0.5, fontFace: F, valign: 'middle' });
  });

  function header(sl, n, t, en) {
    if (n) sl.addText(n, { x: MX, y: 0.42, w: 0.95, h: 0.72, fontFace: NF, fontSize: 32, bold: true, color: ACC, valign: 'middle' });
    sl.addText([{ text: t, options: { fontSize: 26, bold: true, color: INK } }, { text: en ? '　' + en : '', options: { fontSize: 12, color: MUTE } }], { x: n ? MX + 1.0 : MX, y: 0.42, w: CW - (n ? 1 : 0), h: 0.72, fontFace: F, valign: 'middle' });
    sl.addShape('line', { x: MX, y: 1.24, w: CW, h: 0, line: { color: LINE, width: 1 } });
  }

  // ---------- 各章節 ----------
  SECS.forEach((sec, idx) => {
    if (!hasContent(plan, sec.k)) return;
    const n = String(idx + 1).padStart(2, '0');
    const text = (plan.sections[sec.k].text || '').trim();
    const imgs = imgsOf(sec.k);
    const blocks = parseBlocks(text);
    const hasP = blocks.some((b) => b.type === 'p');
    const sideImg = hasP && imgs.length ? imgs[0] : null;
    const pages = paginate(blocks, sideImg ? 6.85 : CW);
    const rest = sideImg ? imgs.slice(1) : imgs;
    let count = 0;
    const slideFor = () => { const sl = pptx.addSlide({ masterName: 'C' }); header(sl, n, sec.t + (count ? '（續）' : ''), count ? '' : sec.en); count++; return sl; };

    for (const p of pages) {
      const sl = slideFor();
      let y = BODY_Y;
      for (const part of p.parts) {
        if (part.type === 'text') {
          const h = Math.min(BODY_Y + BODY_H - y, part.lines * LH + 0.15);
          const runs = part.items.map((it) => ({ text: it.text, options: { bullet: it.bullet ? { code: '25CF', indent: 18 } : false, breakLine: true, paraSpaceBefore: it.gap ? 10 : 0 } }));
          sl.addText(runs, { x: MX, y, w: p.w, h, fontFace: F, fontSize: FS, color: INK, valign: 'top', lineSpacingMultiple: 1.2, margin: 2 });
          y += h;
        } else {
          const cols = part.rows[0].length;
          const rows = part.rows.map((r, ri) => r.map((c) => ({ text: c, options: ri === 0 ? { bold: true, color: 'FFFFFF', fill: { color: NAVY } } : { fill: { color: ri % 2 ? 'FFFFFF' : PALE } } })));
          sl.addTable(rows, { x: MX, y: y + 0.08, w: p.w, colW: Array(cols).fill(p.w / cols), fontFace: F, fontSize: cols > 6 ? 11 : 13, color: INK, border: { type: 'solid', color: LINE, pt: 0.75 }, valign: 'middle', rowH: ROW_H, margin: 0.06 });
          y += part.rows.length * ROW_H + TB_GAP;
        }
      }
      if (p.first && sideImg) placeImage(sl, sideImg, 7.75, BODY_Y, W - 7.75 - MX, BODY_H);
    }
    // 其餘圖片：每頁最多 4 張
    for (let i = 0; i < rest.length; i += 4) {
      const ch = rest.slice(i, i + 4);
      const sl = slideFor();
      const g = 0.3;
      if (ch.length === 1) placeImage(sl, ch[0], MX + 1, BODY_Y, CW - 2, BODY_H);
      else if (ch.length === 2) ch.forEach((im, j) => placeImage(sl, im, MX + j * ((CW + g) / 2), BODY_Y, (CW - g) / 2, BODY_H));
      else ch.forEach((im, j) => placeImage(sl, im, MX + (j % 2) * ((CW + g) / 2), BODY_Y + Math.floor(j / 2) * ((BODY_H + g) / 2), (CW - g) / 2, (BODY_H - g) / 2));
    }
  });

  // ---------- 結尾 ----------
  s = pptx.addSlide();
  s.background = { color: NAVY };
  s.addShape('ellipse', { x: -2.2, y: 3.2, w: 6, h: 6, fill: { color: NAVY, transparency: 100 }, line: { color: NAVY2, width: 1.25 } });
  s.addShape('ellipse', { x: 10.6, y: -1.8, w: 4.6, h: 4.6, fill: { color: NAVY, transparency: 100 }, line: { color: NAVY2, width: 1.25 } });
  s.addText('謝謝聆聽', { x: 0, y: 2.2, w: W, h: 1.2, fontFace: F, fontSize: 48, bold: true, color: 'FFFFFF', align: 'center' });
  s.addShape('rect', { x: W / 2 - 0.4, y: 3.55, w: 0.8, h: 0.06, fill: { color: ACC }, line: { color: ACC } });
  s.addText(title, { x: 0, y: 3.8, w: W, h: 0.6, fontFace: F, fontSize: 20, color: SOFT, align: 'center' });
  s.addText(`${groupName}${members.length ? '｜' + members.join('、') : ''}`, { x: 1, y: 4.45, w: W - 2, h: 0.8, fontFace: F, fontSize: 13, color: SOFT, align: 'center', valign: 'top' });

  await pptx.writeFile({ fileName });
}
