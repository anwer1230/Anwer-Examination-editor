'use strict';

const PptxGenJS = require('pptxgenjs');
const { paletteFor } = require('./theme-utils');

const AR_CHAR_RE = /[\u0600-\u06FF\u0750-\u077F\u08A0-\u08FF]/;
const AR_COUNT_RE = /[\u0600-\u06FF\u0750-\u077F\u08A0-\u08FF]/g;
const EN_COUNT_RE = /[A-Za-z]/g;

function normalizeArabic(text) {
  return String(text || '')
    .replace(/[\u064B-\u065F\u0670\u0640]/g, '')
    .replace(/[أإآ]/g, 'ا')
    .replace(/ى/g, 'ي')
    .replace(/ة/g, 'ه')
    .toLowerCase();
}

function isRtl(text) {
  const s = String(text || '');
  const arCount = (s.match(AR_COUNT_RE) || []).length;
  const enCount = (s.match(EN_COUNT_RE) || []).length;
  if (arCount === 0) return false;
  if (enCount === 0) return true;
  return arCount >= enCount * 0.45;
}

function splitMixedText(text) {
  const s = String(text ?? '');
  if (!s) return [];
  const tokens = s.match(/[\u0600-\u06FF\u0750-\u077F\u08A0-\u08FF]+|[A-Za-z0-9_./:#@+-]+|[^\u0600-\u06FF\u0750-\u077F\u08A0-\u08FFA-Za-z0-9]+/g) || [s];
  const rawRuns = [];
  let defaultLang = isRtl(s) ? 'ar' : 'en';

  for (const tok of tokens) {
    let lang;
    if (AR_CHAR_RE.test(tok)) {
      lang = 'ar';
    } else if (/[A-Za-z]/.test(tok)) {
      lang = 'en';
    } else if (/[0-9]/.test(tok)) {
      lang = rawRuns.length ? rawRuns[rawRuns.length - 1].lang : defaultLang;
    } else {
      lang = rawRuns.length ? rawRuns[rawRuns.length - 1].lang : defaultLang;
    }
    if (rawRuns.length && rawRuns[rawRuns.length - 1].lang === lang) {
      rawRuns[rawRuns.length - 1].text += tok;
    } else {
      rawRuns.push({ lang, text: tok });
    }
  }
  return rawRuns;
}

function buildTextRuns(text, theme, opts = {}) {
  const runs = splitMixedText(text);
  const role = opts.role || 'body';
  const arFont = role === 'head' ? theme.headFont : theme.bodyFont;
  const enFont = theme.latinFont || 'Inter';
  if (!runs.length) {
    return [{ text: '', options: { fontFace: arFont, fontSize: opts.fontSize || 14, color: opts.color || theme.ink } }];
  }
  return runs.map((run) => ({
    text: run.text,
    options: {
      fontFace: run.lang === 'ar' ? arFont : enFont,
      fontSize: opts.fontSize || 14,
      color: opts.color || theme.ink,
      bold: Boolean(opts.bold),
    },
  }));
}

function chooseVisualCategory(slide) {
  if (slide?.layout === 'chart' || (slide?.chart?.labels?.length && slide?.chart?.values?.length)) {
    return { key: 'chart', symbol: '▥', label: 'بيانات ومؤشرات' };
  }
  if (slide?.layout === 'code' || slide?.code) {
    return { key: 'code', symbol: '‹/›', label: 'بنية برمجية' };
  }
  if (slide?.layout === 'table' || (slide?.table?.headers?.length || slide?.table?.rows?.length)) {
    return { key: 'table', symbol: '▦', label: 'جدول ومقارنة' };
  }
  const combined = normalizeArabic([
    slide?.title || '',
    slide?.subtitle || '',
    ...(slide?.keywords || []),
    ...(slide?.bullets || []),
  ].join(' '));

  if (/(بياني|احصا|نسبه|مؤشر|نمو|ارقام|chart|kpi|metric|growth|data|analytics)/.test(combined)) {
    return { key: 'chart', symbol: '▥', label: 'تحليل ومؤشرات' };
  }
  if (/(كود|برمج|تقني|نظام|تطبيق|api|code|script|software|ai|ذكاء|رقمي)/.test(combined)) {
    return { key: 'code', symbol: '‹/›', label: 'تقنية وابتكار' };
  }
  if (/(جدول|مقارن|خطه|مهام|معايير|table|matrix|plan|schedule|تقييم)/.test(combined)) {
    return { key: 'table', symbol: '▦', label: 'تنظيم وهيكلة' };
  }
  if (/(تصدير|باوربوينت|pptx|pdf|نشر|مشاركه|عرض|ملف|تقرير)/.test(combined)) {
    return { key: 'export', symbol: '↗', label: 'إخراج ونشر' };
  }
  if (/(تعليم|طالب|مدرس|درس|منهج|اختبار|جامع|تدريب|اكاديم)/.test(combined)) {
    return { key: 'education', symbol: '◈', label: 'تعليم ومعرفة' };
  }
  if (/(امن|حمايه|خصوص|ثقه|جوده|حوكمه|security|audit|trust)/.test(combined)) {
    return { key: 'security', symbol: '◉', label: 'موثوقية وجودة' };
  }
  if (/(تصميم|الوان|هويه|ثيم|ابداع|فن|واجهه|design|theme|canva|brand)/.test(combined)) {
    return { key: 'design', symbol: '✦', label: 'تصميم وهوية' };
  }
  return { key: 'general', symbol: '✳', label: 'فكرة محورية' };
}

function imageFromData(data) {
  const match = String(data || '').match(/^data:image\/(png|jpeg|jpg|webp);base64,([\s\S]+)$/);
  if (!match) return null;
  const buffer = Buffer.from(match[2], 'base64');
  if (buffer.length > 3 * 1024 * 1024) throw new Error('حجم إحدى الصور يتجاوز الحد.');
  return { data: `image/${match[1] === 'jpg' ? 'jpeg' : match[1]};base64,${buffer.toString('base64')}` };
}

function addVisual(slide, data, theme, slideData) {
  const image = imageFromData(data);
  if (image) {
    slide.addImage({ data: image.data, x: 0.75, y: 1.95, w: 3.35, h: 3.25, transparency: 0 });
    return;
  }
  const soft = theme.soft;
  const category = chooseVisualCategory(slideData);
  slide.addShape('roundRect', {
    x: 0.78, y: 1.98, w: 3.35, h: 3.25, rectRadius: 0.14,
    line: { color: soft, width: 1 },
    fill: { color: soft, transparency: 4 },
  });
  slide.addShape('roundRect', {
    x: 1.02, y: 2.22, w: 2.87, h: 0.34, rectRadius: 0.12,
    line: { color: theme.accent, transparency: 100 },
    fill: { color: theme.accent, transparency: 85 },
  });
  slide.addText(category.label, {
    x: 1.05, y: 2.24, w: 2.8, h: 0.3,
    fontFace: theme.bodyFont, fontSize: 10, bold: true,
    color: theme.accent, align: 'center', valign: 'mid', margin: 0, rtlMode: true,
  });

  if (category.key === 'chart') {
    const heights = [0.65, 1.15, 0.85, 1.38];
    heights.forEach((bh, idx) => {
      slide.addShape('roundRect', {
        x: 1.32 + idx * 0.62, y: 4.18 - bh, w: 0.38, h: bh, rectRadius: 0.05,
        line: { color: theme.accent, transparency: 100 },
        fill: { color: theme.accent, transparency: idx === 3 ? 0 : 25 },
      });
    });
  } else if (category.key === 'table') {
    for (let r = 0; r < 3; r++) {
      for (let c = 0; c < 3; c++) {
        slide.addShape('roundRect', {
          x: 1.2 + c * 0.86, y: 2.82 + r * 0.52, w: 0.76, h: 0.4, rectRadius: 0.04,
          line: { color: theme.accent, transparency: 65, width: 0.8 },
          fill: { color: r === 0 ? theme.accent : theme.white, transparency: r === 0 ? 15 : 10 },
        });
      }
    }
  } else if (category.key === 'code') {
    slide.addShape('roundRect', {
      x: 1.05, y: 2.75, w: 2.82, h: 1.55, rectRadius: 0.08,
      line: { color: theme.ink, transparency: 80 },
      fill: { color: '102A43' },
    });
    slide.addText('</>', {
      x: 1.15, y: 3.05, w: 2.6, h: 0.9,
      fontFace: 'Consolas', fontSize: 34, bold: true,
      color: '56CCF2', align: 'center', valign: 'mid', margin: 0,
    });
  } else {
    slide.addShape('ellipse', {
      x: 1.72, y: 2.78, w: 1.48, h: 1.48,
      line: { color: theme.accent, transparency: 70, width: 1.2 },
      fill: { color: theme.white, transparency: 15 },
    });
    slide.addText(category.symbol, {
      x: 1.72, y: 2.82, w: 1.48, h: 1.4,
      fontFace: 'Arial', fontSize: 44, color: theme.accent,
      bold: true, align: 'center', valign: 'mid', margin: 0,
    });
  }

  slide.addShape('line', {
    x: 1.35, y: 4.78, w: 2.2, h: 0,
    line: { color: theme.accent, width: 1.5, transparency: 45 },
  });
}

function resolveLayout(data, index) {
  if (data.type === 'cover' || index === 0 || data.layout === 'cover') return 'cover';
  if (data.layout && ['code', 'table', 'chart', 'bullets'].includes(data.layout)) return data.layout;
  if (data.code) return 'code';
  if (data.table && ((data.table.headers && data.table.headers.length) || (data.table.rows && data.table.rows.length))) return 'table';
  if (data.chart && Array.isArray(data.chart.labels) && data.chart.labels.length && Array.isArray(data.chart.values) && data.chart.values.length) return 'chart';
  return 'bullets';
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

  for (const [index, data] of deck.entries()) {
    const slide = pptx.addSlide();
    slide.background = { color: theme.bg };
    slide.addShape('rect', { x: 0, y: 0, w: 0.105, h: height, line: { color: theme.accent, transparency: 100 }, fill: { color: theme.accent } });
    slide.addShape('rect', { x: 0, y: 0, w: width, h: 0.085, line: { color: theme.accent, transparency: 100 }, fill: { color: theme.accent, transparency: 10 } });

    const layout = resolveLayout(data, index);

    if (layout === 'cover') {
      const rtlTitle = isRtl(data.title);
      slide.addShape('ellipse', { x: 9.75, y: -1.15, w: 4.5, h: 4.5, line: { color: theme.soft, transparency: 100 }, fill: { color: theme.soft, transparency: 25 } });
      slide.addShape('ellipse', { x: 10.8, y: 0.25, w: 2.05, h: 2.05, line: { color: theme.accent, transparency: 100 }, fill: { color: theme.accent, transparency: 8 } });
      slide.addText(
        buildTextRuns(data.title || 'عرض تقديمي', theme, { role: 'head', fontSize: 35, bold: true, color: theme.ink }),
        { x: 0.95, y: 1.6, w: 9.9, h: 1.65, align: rtlTitle ? 'right' : 'left', valign: 'mid', margin: 0, rtlMode: rtlTitle }
      );
      if (data.subtitle) {
        const rtlSub = isRtl(data.subtitle);
        slide.addText(
          buildTextRuns(data.subtitle, theme, { role: 'body', fontSize: 18, color: theme.accent }),
          { x: 0.98, y: 3.5, w: 8.7, h: 0.8, align: rtlSub ? 'right' : 'left', margin: 0, rtlMode: rtlSub }
        );
      }
      slide.addShape('line', { x: 0.98, y: 4.55, w: 1.05, h: 0, line: { color: theme.accent, width: 3, beginArrowType: 'none' } });
      slide.addText('شرائح  ·  استوديو العروض الذكية', { x: 0.98, y: 6.72, w: 5.1, h: 0.25, fontFace: theme.bodyFont, fontSize: 9, color: theme.ink, transparency: 30, margin: 0, rtlMode: true });
      continue;
    }

    const rtlTitle = isRtl(data.title);
    slide.addText(
      buildTextRuns(data.title || `الشريحة ${index + 1}`, theme, { role: 'head', fontSize: 25, bold: true, color: theme.ink }),
      { x: 0.82, y: 0.55, w: 11.55, h: 0.65, align: rtlTitle ? 'right' : 'left', margin: 0, rtlMode: rtlTitle }
    );
    if (data.subtitle) {
      const rtlSub = isRtl(data.subtitle);
      slide.addText(
        buildTextRuns(data.subtitle, theme, { role: 'body', fontSize: 12, color: theme.accent }),
        { x: 0.85, y: 1.25, w: 11.4, h: 0.4, align: rtlSub ? 'right' : 'left', margin: 0, rtlMode: rtlSub }
      );
    }
    slide.addShape('line', { x: 0.84, y: 1.82, w: 11.6, h: 0, line: { color: theme.soft, width: 1.2 } });

    const hasUserImg = Boolean(imageFromData(data.visual_data));
    const showVisualPanel = hasUserImg || (autoVisuals !== false && layout === 'bullets');

    if (layout === 'code') {
      const codeStr = String(data.code || '// Add your code here').slice(0, 2600);
      const codeY = 2.05;
      const codeH = data.bullets?.length ? 3.15 : 4.25;
      slide.addShape('roundRect', {
        x: 0.85, y: codeY, w: 11.6, h: codeH, rectRadius: 0.12,
        line: { color: '1E3A5F', width: 1 },
        fill: { color: '102A43' },
      });
      slide.addShape('rect', {
        x: 0.85, y: codeY, w: 11.6, h: 0.36,
        line: { color: '1E3A5F', transparency: 100 },
        fill: { color: '183451' },
      });
      ['EB5757', 'F2994A', '27AE60'].forEach((dotColor, idx) => {
        slide.addShape('ellipse', {
          x: 1.08 + idx * 0.22, y: codeY + 0.12, w: 0.12, h: 0.12,
          line: { color: dotColor, transparency: 100 }, fill: { color: dotColor },
        });
      });
      slide.addText('CODE · LTR', {
        x: 10.6, y: codeY + 0.05, w: 1.65, h: 0.26,
        fontFace: 'Inter', fontSize: 8.5, bold: true, color: '829AB1', align: 'right', margin: 0,
      });
      slide.addText(codeStr, {
        x: 1.1, y: codeY + 0.45, w: 11.1, h: codeH - 0.6,
        fontFace: 'Consolas', fontSize: 12, color: 'E2E8F0',
        align: 'left', valign: 'top', margin: 0, rtlMode: false, fit: 'shrink',
      });
      if (Array.isArray(data.bullets) && data.bullets.length) {
        data.bullets.slice(0, 2).forEach((b, bIdx) => {
          const rtl = isRtl(b);
          slide.addText(buildTextRuns(b, theme, { fontSize: 13, color: theme.ink }), {
            x: 0.95, y: 5.45 + bIdx * 0.55, w: 11.3, h: 0.45,
            align: rtl ? 'right' : 'left', valign: 'mid', margin: 0, rtlMode: rtl,
          });
        });
      }
    } else if (layout === 'table') {
      const headers = Array.isArray(data.table?.headers) ? data.table.headers : [];
      const rows = Array.isArray(data.table?.rows) ? data.table.rows : [];
      const colCount = Math.max(headers.length, ...rows.map((r) => (Array.isArray(r) ? r.length : 0)), 2);
      const tableRows = [];
      if (headers.length) {
        tableRows.push(
          Array.from({ length: colCount }, (_, ci) => {
            const cellText = String(headers[ci] ?? '');
            const rtl = isRtl(cellText);
            return {
              text: buildTextRuns(cellText, theme, { role: 'head', fontSize: 13, bold: true, color: 'FFFFFF' }),
              options: {
                fill: { color: theme.accent },
                color: 'FFFFFF',
                bold: true,
                align: rtl ? 'right' : 'left',
                valign: 'mid',
                margin: [6, 8, 6, 8],
              },
            };
          })
        );
      }
      rows.slice(0, 7).forEach((row, ri) => {
        const arr = Array.isArray(row) ? row : [String(row || '')];
        tableRows.push(
          Array.from({ length: colCount }, (_, ci) => {
            const cellText = String(arr[ci] ?? '');
            const rtl = isRtl(cellText);
            return {
              text: buildTextRuns(cellText, theme, { role: 'body', fontSize: 12, color: theme.ink }),
              options: {
                fill: { color: ri % 2 === 0 ? (theme.white || 'FFFFFF') : theme.soft },
                color: theme.ink,
                align: rtl ? 'right' : 'left',
                valign: 'mid',
                margin: [5, 8, 5, 8],
              },
            };
          })
        );
      });
      if (tableRows.length) {
        slide.addTable(tableRows, {
          x: 0.85,
          y: 2.05,
          w: 11.6,
          rowH: 0.52,
          border: { pt: 0.75, color: theme.soft },
          autoPage: false,
        });
      }
    } else if (layout === 'chart' && data.chart?.labels?.length && data.chart?.values?.length) {
      const chartType = { bar: pptx.ChartType.bar, line: pptx.ChartType.line, pie: pptx.ChartType.pie }[data.chart.type] || pptx.ChartType.bar;
      const hasBullets = Array.isArray(data.bullets) && data.bullets.length > 0;
      const chartX = hasBullets ? 0.85 : 1.15;
      const chartW = hasBullets ? 6.45 : 10.9;
      slide.addShape('roundRect', {
        x: chartX, y: 2.02, w: chartW, h: 4.35, rectRadius: 0.12,
        line: { color: theme.soft, width: 1 },
        fill: { color: theme.white || 'FFFFFF', transparency: 5 },
      });
      slide.addChart(
        chartType,
        [{ name: data.chart.title || 'البيانات', labels: data.chart.labels, values: data.chart.values.map((v) => Number(v) || 0) }],
        {
          x: chartX + 0.2,
          y: 2.15,
          w: chartW - 0.4,
          h: 4.05,
          showTitle: Boolean(data.chart.title),
          title: data.chart.title || '',
          titleColor: theme.ink,
          titleFontFace: theme.headFont,
          titleFontSize: 13,
          showLegend: data.chart.type === 'pie',
          legendPos: 'b',
          showValue: true,
          chartColors: [theme.accent, theme.soft, 'E9825F', '27AE60', '8064B5', '168697'],
          showCatName: true,
          showValAxisTitle: false,
          showCatAxisTitle: false,
        }
      );
      if (hasBullets) {
        data.bullets.slice(0, 5).forEach((bullet, bulletIndex) => {
          const rtl = isRtl(bullet);
          const y = 2.1 + bulletIndex * 0.78;
          slide.addShape('ellipse', { x: rtl ? 12.3 : 7.55, y: y + 0.14, w: 0.11, h: 0.11, line: { color: theme.accent, transparency: 100 }, fill: { color: theme.accent } });
          slide.addText(
            buildTextRuns(bullet, theme, { fontSize: 14, color: theme.ink }),
            { x: 7.75, y, w: 4.42, h: 0.65, align: rtl ? 'right' : 'left', valign: 'mid', margin: 0.04, rtlMode: rtl, fit: 'shrink' }
          );
        });
      }
    } else {
      if (showVisualPanel) {
        addVisual(slide, data.visual_data, theme, data);
      }

      const bullets = (data.bullets || []).slice(0, 6);
      bullets.forEach((bullet, bulletIndex) => {
        const rtl = isRtl(bullet);
        const y = 2.02 + bulletIndex * 0.68;
        const textX = showVisualPanel ? 4.4 : 0.95;
        const textWidth = showVisualPanel ? 7.8 : 11.3;
        const markerX = rtl ? 12.3 : textX - 0.23;
        slide.addShape('ellipse', { x: markerX, y: y + 0.12, w: 0.11, h: 0.11, line: { color: theme.accent, transparency: 100 }, fill: { color: theme.accent } });
        slide.addText(
          buildTextRuns(bullet, theme, { fontSize: 15, color: theme.ink }),
          { x: textX, y, w: textWidth, h: 0.56, align: rtl ? 'right' : 'left', valign: 'mid', margin: 0.04, rtlMode: rtl, fit: 'shrink' }
        );
      });

      if (data.chart?.labels && data.chart?.values) {
        const chartType = { bar: pptx.ChartType.bar, line: pptx.ChartType.line, pie: pptx.ChartType.pie }[data.chart.type] || pptx.ChartType.bar;
        slide.addChart(
          chartType,
          [{ name: data.chart.title || 'البيانات', labels: data.chart.labels, values: data.chart.values.map((v) => Number(v) || 0) }],
          { x: 0.9, y: 5.55, w: 5.5, h: 1.35, showTitle: false, showLegend: false, showValue: true, chartColors: [theme.accent, theme.soft, 'E9825F', '719886'], showCatName: true, showValAxisTitle: false, showCatAxisTitle: false }
        );
      }
    }

    if (data.note && layout !== 'code') {
      const rtlNote = isRtl(data.note);
      slide.addShape('roundRect', {
        x: 0.85, y: 6.45, w: 11.6, h: 0.44, rectRadius: 0.08,
        line: { color: theme.accent, transparency: 70, width: 0.8 },
        fill: { color: theme.soft, transparency: 20 },
      });
      slide.addText(
        buildTextRuns(data.note, theme, { fontSize: 11, bold: true, color: theme.ink }),
        { x: 1.05, y: 6.47, w: 11.2, h: 0.4, align: rtlNote ? 'right' : 'left', valign: 'mid', margin: 0, rtlMode: rtlNote }
      );
    }

    slide.addText(String(index + 1).padStart(2, '0'), { x: 0.78, y: 7.04, w: 0.45, h: 0.18, fontFace: 'Inter', fontSize: 8, color: theme.accent, margin: 0 });
  }
  return pptx;
}

module.exports = { createPptx, splitMixedText, chooseVisualCategory };
