'use strict';

const PptxGenJS = require('pptxgenjs');
const { paletteFor } = require('./theme-utils');

function isRtl(text) {
  return /[\u0600-\u06ff]/.test(String(text || ''));
}

function imageFromData(data) {
  const match = String(data || '').match(/^data:image\/(png|jpeg|jpg|webp);base64,([\s\S]+)$/);
  if (!match) return null;
  const buffer = Buffer.from(match[2], 'base64');
  if (buffer.length > 3 * 1024 * 1024) throw new Error('حجم إحدى الصور يتجاوز الحد.');
  return { data: `image/${match[1] === 'jpg' ? 'jpeg' : match[1]};base64,${buffer.toString('base64')}` };
}

function addVisual(slide, data, theme) {
  const image = imageFromData(data);
  if (image) {
    slide.addImage({ data: image.data, x: 0.75, y: 1.67, w: 3.35, h: 3.2, transparency: 0 });
    return;
  }
  const soft = theme.soft;
  slide.addShape('roundRect', { x: 0.78, y: 1.67, w: 3.35, h: 3.2, rectRadius: 0.15, line: { color: soft, transparency: 100 }, fill: { color: soft, transparency: 3 } });
  const symbols = ['✳', '◈', '↗', '◉', '✣', '▦'];
  slide.addText(symbols[(Math.abs(slide._slideNum || 1) - 1) % symbols.length], { x: 1.25, y: 2.2, w: 2.4, h: 1.6, fontFace: 'Arial', fontSize: 67, color: theme.accent, bold: true, align: 'center', valign: 'mid', margin: 0 });
}

async function createPptx(deck, template, autoVisuals, customTheme) {
  const theme = paletteFor(template, customTheme);
  const pptx = new PptxGenJS();
  pptx.layout = 'LAYOUT_WIDE';
  pptx.author = 'شرائح — استوديو العروض الذكية';
  pptx.subject = 'عرض عربي وإنجليزي قابل للتحرير';
  pptx.title = deck[0].title || 'عرض شرائح';
  pptx.lang = 'ar-SA';
  pptx.theme = { headFontFace: theme.headFont, bodyFontFace: theme.bodyFont, lang: 'ar-SA' };
  const width = 13.333;
  const height = 7.5;
  const fontFor = (text, role = 'body') => isRtl(text) ? (role === 'head' ? theme.headFont : theme.bodyFont) : theme.latinFont;

  for (const [index, data] of deck.entries()) {
    const slide = pptx.addSlide();
    slide.background = { color: theme.bg };
    slide.addShape('rect', { x: 0, y: 0, w: 0.105, h: height, line: { color: theme.accent, transparency: 100 }, fill: { color: theme.accent } });
    slide.addShape('rect', { x: 0, y: 0, w: width, h: 0.085, line: { color: theme.accent, transparency: 100 }, fill: { color: theme.accent, transparency: 10 } });

    if (data.type === 'cover' || index === 0) {
      slide.addShape('ellipse', { x: 9.75, y: -1.15, w: 4.5, h: 4.5, line: { color: theme.soft, transparency: 100 }, fill: { color: theme.soft, transparency: 25 } });
      slide.addShape('ellipse', { x: 10.8, y: 0.25, w: 2.05, h: 2.05, line: { color: theme.accent, transparency: 100 }, fill: { color: theme.accent, transparency: 8 } });
      slide.addText(data.title || 'عرض تقديمي', { x: 0.95, y: 1.6, w: 9.9, h: 1.65, fontFace: fontFor(data.title, 'head'), fontSize: 35, bold: true, color: theme.ink, align: isRtl(data.title) ? 'right' : 'left', valign: 'mid', margin: 0, breakLine: false, rtlMode: isRtl(data.title) });
      if (data.subtitle) slide.addText(data.subtitle, { x: 0.98, y: 3.5, w: 8.7, h: 0.8, fontFace: fontFor(data.subtitle), fontSize: 18, color: theme.accent, align: isRtl(data.subtitle) ? 'right' : 'left', margin: 0, rtlMode: isRtl(data.subtitle) });
      slide.addShape('line', { x: 0.98, y: 4.55, w: 1.05, h: 0, line: { color: theme.accent, width: 3, beginArrowType: 'none' } });
      slide.addText('شرائح  ·  استوديو العروض الذكية', { x: 0.98, y: 6.72, w: 5.1, h: 0.25, fontFace: theme.bodyFont, fontSize: 9, color: theme.ink, transparency: 30, margin: 0 });
      continue;
    }

    const rtlTitle = isRtl(data.title);
    slide.addText(data.title || `الشريحة ${index + 1}`, { x: 0.82, y: 0.55, w: 11.55, h: 0.65, fontFace: fontFor(data.title, 'head'), fontSize: 25, bold: true, color: theme.ink, align: rtlTitle ? 'right' : 'left', margin: 0, rtlMode: rtlTitle });
    if (data.subtitle) slide.addText(data.subtitle, { x: 0.85, y: 1.25, w: 11.4, h: 0.4, fontFace: fontFor(data.subtitle), fontSize: 11, color: theme.accent, align: isRtl(data.subtitle) ? 'right' : 'left', margin: 0, rtlMode: isRtl(data.subtitle) });
    slide.addShape('line', { x: 0.84, y: 1.82, w: 11.6, h: 0, line: { color: theme.soft, width: 1.2 } });
    if (data.visual_data) addVisual(slide, data.visual_data, theme);
    else if (autoVisuals !== false) addVisual(slide, null, theme);

    const bullets = (data.bullets || []).slice(0, 6);
    bullets.forEach((bullet, bulletIndex) => {
      const rtl = isRtl(bullet);
      const y = 2 + bulletIndex * 0.7;
      const textX = (data.visual_data || autoVisuals !== false) ? 4.4 : 0.95;
      const textWidth = (data.visual_data || autoVisuals !== false) ? 7.8 : 11.3;
      const markerX = rtl ? 12.3 : textX - 0.23;
      slide.addShape('ellipse', { x: markerX, y: y + 0.1, w: 0.11, h: 0.11, line: { color: theme.accent, transparency: 100 }, fill: { color: theme.accent } });
      slide.addText(bullet, { x: textX, y, w: textWidth, h: 0.55, fontFace: fontFor(bullet), fontSize: 15, color: theme.ink, align: rtl ? 'right' : 'left', valign: 'mid', margin: 0.04, breakLine: false, rtlMode: rtl, fit: 'shrink' });
    });

    if (data.chart?.labels && data.chart?.values) {
      const chartType = { bar: pptx.ChartType.bar, line: pptx.ChartType.line, pie: pptx.ChartType.pie }[data.chart.type] || pptx.ChartType.bar;
      slide.addChart(chartType, [{ name: data.chart.title || 'البيانات', labels: data.chart.labels, values: data.chart.values }], { x: 0.9, y: 5.6, w: 5.5, h: 1.35, showTitle: false, showLegend: false, showValue: true, chartColors: [theme.accent, theme.soft, 'E9825F', '719886'], showCatName: true, showValAxisTitle: false, showCatAxisTitle: false });
    }
    slide.addText(String(index + 1).padStart(2, '0'), { x: 0.78, y: 7.04, w: 0.45, h: 0.18, fontFace: 'Inter', fontSize: 8, color: theme.accent, margin: 0 });
  }
  return pptx;
}

module.exports = { createPptx };
