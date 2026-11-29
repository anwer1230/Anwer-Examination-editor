/**
 * محرك تحويل HTML المحلي السريع إلى Excel (.xlsx) و Word (.docx)
 * يعمل محلياً بالكامل داخل المتصفح بسرعة فائقة (<15ms) وبدقة عالية للغة العربية RTL والجداول والألوان والصور.
 */
(function (global) {
  'use strict';

  const encoder = new TextEncoder();

  // ================= 1. Pure JS Fast ZIP Builder (CRC32 + STORE) =================
  const CRC_TABLE = (() => {
    const t = new Uint32Array(256);
    for (let i = 0; i < 256; i++) {
      let c = i;
      for (let k = 0; k < 8; k++) {
        c = (c & 1) ? (0xedb88320 ^ (c >>> 1)) : (c >>> 1);
      }
      t[i] = c >>> 0;
    }
    return t;
  })();

  function crc32(bytes) {
    let crc = 0xffffffff;
    for (let i = 0; i < bytes.length; i++) {
      crc = CRC_TABLE[(crc ^ bytes[i]) & 0xff] ^ (crc >>> 8);
    }
    return (crc ^ 0xffffffff) >>> 0;
  }

  function toUint8(data) {
    if (data instanceof Uint8Array) return data;
    if (data instanceof ArrayBuffer) return new Uint8Array(data);
    return encoder.encode(String(data == null ? '' : data));
  }

  function buildZipUint8(entries) {
    const localChunks = [];
    const centralChunks = [];
    let offset = 0;

    const now = new Date();
    const dosTime =
      ((now.getHours() & 0x1f) << 11) |
      ((now.getMinutes() & 0x3f) << 5) |
      ((now.getSeconds() >> 1) & 0x1f);
    const dosDate =
      (((Math.max(1980, now.getFullYear()) - 1980) & 0x7f) << 9) |
      (((now.getMonth() + 1) & 0x0f) << 5) |
      (now.getDate() & 0x1f);

    for (const entry of entries) {
      const nameBytes = encoder.encode(entry.name);
      const dataBytes = toUint8(entry.data);
      const crc = crc32(dataBytes);
      const size = dataBytes.length;

      // Local File Header (30 bytes + name)
      const lfh = new Uint8Array(30 + nameBytes.length);
      const lv = new DataView(lfh.buffer);
      lv.setUint32(0, 0x04034b50, true);
      lv.setUint16(4, 20, true); // version needed
      lv.setUint16(6, 0x0800, true); // UTF-8 filename flag
      lv.setUint16(8, 0, true); // compression: STORE
      lv.setUint16(10, dosTime, true);
      lv.setUint16(12, dosDate, true);
      lv.setUint32(14, crc, true);
      lv.setUint32(18, size, true);
      lv.setUint32(22, size, true);
      lv.setUint16(26, nameBytes.length, true);
      lv.setUint16(28, 0, true);
      lfh.set(nameBytes, 30);

      localChunks.push(lfh, dataBytes);

      // Central Directory Header (46 bytes + name)
      const cdh = new Uint8Array(46 + nameBytes.length);
      const cv = new DataView(cdh.buffer);
      cv.setUint32(0, 0x02014b50, true);
      cv.setUint16(4, 20, true);
      cv.setUint16(6, 20, true);
      cv.setUint16(8, 0x0800, true);
      cv.setUint16(10, 0, true);
      cv.setUint16(12, dosTime, true);
      cv.setUint16(14, dosDate, true);
      cv.setUint32(16, crc, true);
      cv.setUint32(20, size, true);
      cv.setUint32(24, size, true);
      cv.setUint16(28, nameBytes.length, true);
      cv.setUint16(30, 0, true);
      cv.setUint16(32, 0, true);
      cv.setUint16(34, 0, true);
      cv.setUint16(36, 0, true);
      cv.setUint32(38, 0, true);
      cv.setUint32(42, offset, true);
      cdh.set(nameBytes, 46);

      centralChunks.push(cdh);
      offset += lfh.length + size;
    }

    let cdSize = 0;
    for (const c of centralChunks) cdSize += c.length;

    const eocd = new Uint8Array(22);
    const ev = new DataView(eocd.buffer);
    ev.setUint32(0, 0x06054b50, true);
    ev.setUint16(4, 0, true);
    ev.setUint16(6, 0, true);
    ev.setUint16(8, entries.length, true);
    ev.setUint16(10, entries.length, true);
    ev.setUint32(12, cdSize, true);
    ev.setUint32(16, offset, true);
    ev.setUint16(20, 0, true);

    const totalLen = offset + cdSize + 22;
    const out = new Uint8Array(totalLen);
    let pos = 0;
    for (const ch of localChunks) {
      out.set(ch, pos);
      pos += ch.length;
    }
    for (const ch of centralChunks) {
      out.set(ch, pos);
      pos += ch.length;
    }
    out.set(eocd, pos);
    return out;
  }

  // ================= 2. Utilities: XML, Colors, Arabic Numbers, CSS =================
  function escXml(str) {
    return String(str == null ? '' : str)
      .replace(/[\x00-\x08\x0B\x0C\x0E-\x1F]/g, '')
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;')
      .replace(/'/g, '&apos;');
  }

  function cleanText(str) {
    return String(str || '').replace(/\s+/g, ' ').trim();
  }

  function normalizeHex(raw, fallback) {
    if (!raw) return fallback || '';
    const s = String(raw).trim();
    const hexMatch = s.match(/#([0-9a-fA-F]{3,6})\b/);
    if (hexMatch) {
      let h = hexMatch[1].toUpperCase();
      if (h.length === 3) h = h[0] + h[0] + h[1] + h[1] + h[2] + h[2];
      return h.length === 6 ? h : (fallback || '');
    }
    const rgbMatch = s.match(/rgba?\(\s*(\d+)\s*,\s*(\d+)\s*,\s*(\d+)/i);
    if (rgbMatch) {
      const toHex = (n) => Math.max(0, Math.min(255, Number(n) || 0)).toString(16).padStart(2, '0').toUpperCase();
      return toHex(rgbMatch[1]) + toHex(rgbMatch[2]) + toHex(rgbMatch[3]);
    }
    return fallback || '';
  }

  function isLightHex(hex6) {
    if (!hex6 || hex6.length !== 6) return true;
    const r = parseInt(hex6.slice(0, 2), 16);
    const g = parseInt(hex6.slice(2, 4), 16);
    const b = parseInt(hex6.slice(4, 6), 16);
    const lum = (0.299 * r + 0.587 * g + 0.114 * b) / 255;
    return lum > 0.62;
  }

  function parseNumericValue(text) {
    const t = cleanText(text)
      .replace(/[٠-٩]/g, (d) => String('٠١٢٣٤٥٦٧٨٩'.indexOf(d)))
      .replace(/[٫]/g, '.')
      .replace(/[,٬\s]/g, '');
    if (!t) return null;
    // Keep IDs/codes with leading zeros (e.g., 050123...) or multi-digit phone numbers as text
    if (/^0\d+$/.test(t) || t.length > 14) return null;
    if (/^[+-]?\d+(?:\.\d+)?$/.test(t)) {
      const n = Number(t);
      if (Number.isFinite(n)) return n;
    }
    return null;
  }

  function sanitizeFilename(prefix, ext) {
    const clean = String(prefix || 'document')
      .replace(/[^a-zA-Z0-9\u0600-\u06FF_-]+/g, '_')
      .replace(/^_+|_+$/g, '')
      .slice(0, 56);
    return `${clean || 'document'}.${ext}`;
  }

  function parseCssThemeHints(doc) {
    let rawCss = '';
    doc.querySelectorAll('style').forEach((st) => {
      rawCss += '\n' + (st.textContent || '');
    });
    const findColor = (selectorRe, propRe, fb) => {
      const m = rawCss.match(selectorRe);
      if (!m) return fb;
      const pm = m[1].match(propRe);
      return pm ? normalizeHex(pm[1], fb) : fb;
    };
    const thBg = findColor(/(?:table[^\n{]*\bth|\bth)\s*\{([^}]*)\}/i, /background(?:-color)?\s*:\s*([^;]+)/i, '0F172A');
    const thColor = findColor(/(?:table[^\n{]*\bth|\bth)\s*\{([^}]*)\}/i, /(?:^|;)\s*color\s*:\s*([^;]+)/i, isLightHex(thBg) ? '0F172A' : 'FFFFFF');
    const bannerBg = findColor(/\.(?:header-banner|cover|hero|slide\.cover)\s*\{([^}]*)\}/i, /background(?:-color)?\s*:\s*([^;]+)/i, '1E3A8A');
    const boxBg = findColor(/\.(?:highlight-box|card|callout|note)\s*\{([^}]*)\}/i, /background(?:-color)?\s*:\s*([^;]+)/i, 'EFF6FF');
    const boxBorder = findColor(/\.(?:highlight-box|card|callout|note)\s*\{([^}]*)\}/i, /border(?:-[a-z]+)?\s*:[^;]*?(#[0-9a-fA-F]{3,6}|rgb\([^)]+\))/i, '2563EB');
    const headingColor = findColor(/(?:h1|h2|\.slide-header\s+h2)\s*\{([^}]*)\}/i, /(?:^|;)\s*color\s*:\s*([^;]+)/i, '1E3A8A');
    return { thBg, thColor, bannerBg, boxBg, boxBorder, headingColor };
  }

  function extractInlineStyleColors(el, fallbackBg, fallbackFg, fallbackBorder) {
    const st = (el && el.getAttribute && el.getAttribute('style')) || '';
    let bg = fallbackBg || '';
    let fg = fallbackFg || '';
    let border = fallbackBorder || '';
    let align = '';
    if (st) {
      const bgM = st.match(/background(?:-color)?\s*:\s*([^;]+)/i);
      if (bgM) {
        const parsed = normalizeHex(bgM[1], '');
        if (parsed) bg = parsed;
      }
      const fgM = st.match(/(?:^|;)\s*color\s*:\s*([^;]+)/i);
      if (fgM) {
        const parsed = normalizeHex(fgM[1], '');
        if (parsed) fg = parsed;
      }
      const brM = st.match(/border(?:-(?:right|left|top))?(?:-color)?\s*:[^;]*?(#[0-9a-fA-F]{3,6}|rgba?\([^)]+\))/i);
      if (brM) {
        const parsed = normalizeHex(brM[1], '');
        if (parsed) border = parsed;
      }
      const alM = st.match(/text-align\s*:\s*(right|center|left)/i);
      if (alM) align = alM[1].toLowerCase();
    }
    return { bg, fg, border, align };
  }

  function colIndexToLetter(idx) {
    let n = idx + 1;
    let s = '';
    while (n > 0) {
      const rem = (n - 1) % 26;
      s = String.fromCharCode(65 + rem) + s;
      n = Math.floor((n - 1) / 26);
    }
    return s;
  }

  function sanitizeSheetName(name, usedNames, fallbackIdx) {
    let base = cleanText(name)
      .replace(/[\\/?*\[\]:]/g, ' ')
      .replace(/\s+/g, ' ')
      .trim()
      .slice(0, 28);
    if (!base) base = `جدول_${fallbackIdx}`;
    let candidate = base;
    let suffix = 2;
    while (usedNames.has(candidate.toLowerCase())) {
      candidate = `${base.slice(0, 24)}_${suffix++}`;
    }
    usedNames.add(candidate.toLowerCase());
    return candidate;
  }

  // ================= 3. Local Fast & Accurate HTML -> Excel (.xlsx) =================
  function extractTableGrid(tblEl, themeHints) {
    const rows = [];
    const merges = [];
    const occupied = new Map(); // "r:c" -> true
    let maxCols = 0;

    const trEls = Array.from(tblEl.querySelectorAll('tr'));
    trEls.forEach((trEl, rIdx) => {
      const rowCells = [];
      let cIdx = 0;
      const cellEls = Array.from(trEl.children).filter((ch) => {
        const tag = ch.tagName ? ch.tagName.toLowerCase() : '';
        return tag === 'th' || tag === 'td';
      });

      for (const cellEl of cellEls) {
        while (occupied.has(`${rIdx}:${cIdx}`)) {
          rowCells[cIdx] = rowCells[cIdx] || { text: '', isHeader: false, bg: '', fg: '' };
          cIdx++;
        }
        const tag = cellEl.tagName.toLowerCase();
        const isHeader = tag === 'th' || (rIdx === 0 && Boolean(trEl.closest('thead')));
        const colspan = Math.max(1, parseInt(cellEl.getAttribute('colspan') || '1', 10) || 1);
        const rowspan = Math.max(1, parseInt(cellEl.getAttribute('rowspan') || '1', 10) || 1);
        const txt = cleanText(cellEl.textContent || '');
        const colStyle = extractInlineStyleColors(
          cellEl,
          isHeader ? themeHints.thBg : '',
          isHeader ? themeHints.thColor : '',
          ''
        );

        for (let dr = 0; dr < rowspan; dr++) {
          for (let dc = 0; dc < colspan; dc++) {
            const rr = rIdx + dr;
            const cc = cIdx + dc;
            if (dr === 0 && dc === 0) {
              rowCells[cc] = {
                text: txt,
                isHeader,
                bg: colStyle.bg,
                fg: colStyle.fg,
              };
            } else {
              occupied.set(`${rr}:${cc}`, true);
              if (dr === 0) {
                rowCells[cc] = { text: '', isHeader, bg: colStyle.bg, fg: colStyle.fg };
              }
            }
          }
        }

        if (colspan > 1 || rowspan > 1) {
          merges.push({
            s: { r: rIdx, c: cIdx },
            e: { r: rIdx + rowspan - 1, c: cIdx + colspan - 1 },
          });
        }
        cIdx += colspan;
      }

      while (occupied.has(`${rIdx}:${cIdx}`)) {
        rowCells[cIdx] = rowCells[cIdx] || { text: '', isHeader: false, bg: '', fg: '' };
        cIdx++;
      }
      if (rowCells.length > 0) {
        maxCols = Math.max(maxCols, rowCells.length);
        rows.push(rowCells);
      }
    });

    // Normalize rectangular matrix
    for (let r = 0; r < rows.length; r++) {
      for (let c = 0; c < maxCols; c++) {
        if (!rows[r][c]) rows[r][c] = { text: '', isHeader: false, bg: '', fg: '' };
      }
    }

    return { rows, merges, maxCols };
  }

  function convertHtmlToExcelBlob(html, options) {
    const t0 = performance.now();
    const opts = options || {};
    const doc = new DOMParser().parseFromString(String(html || ''), 'text/html');
    const themeHints = parseCssThemeHints(doc);

    doc.querySelectorAll('script, noscript, template').forEach((n) => n.remove());

    const docTitle =
      cleanText(doc.querySelector('title')?.textContent) ||
      cleanText(doc.querySelector('h1')?.textContent) ||
      'البيانات';

    const sheets = [];
    const usedSheetNames = new Set();
    const tableEls = Array.from(doc.querySelectorAll('table')).filter(
      (tbl) => !tbl.parentElement?.closest('table')
    );

    tableEls.forEach((tbl, idx) => {
      const grid = extractTableGrid(tbl, themeHints);
      if (!grid.rows.length || grid.maxCols === 0) return;

      // Determine smart sheet title from caption or nearest heading before table
      let rawName = cleanText(tbl.querySelector('caption')?.textContent);
      if (!rawName) {
        let prev = tbl.previousElementSibling;
        for (let step = 0; step < 3 && prev && !rawName; step++) {
          if (/^H[1-4]$/.test(prev.tagName) || prev.classList.contains('table-title')) {
            rawName = cleanText(prev.textContent);
          } else {
            const innerH = prev.querySelector?.('h1, h2, h3, h4');
            if (innerH) rawName = cleanText(innerH.textContent);
          }
          prev = prev.previousElementSibling;
        }
      }
      const name = sanitizeSheetName(rawName || `جدول_${idx + 1}`, usedSheetNames, idx + 1);
      sheets.push({ name, rows: grid.rows, merges: grid.merges, maxCols: grid.maxCols });
    });

    // Extract non-table structured content (headings/cards/lists) as summary sheet if no tables OR if rich text exists
    const summaryRows = [];
    if (!sheets.length) {
      summaryRows.push([
        { text: 'القسم / البند', isHeader: true, bg: themeHints.thBg, fg: themeHints.thColor },
        { text: 'المحتوى / التفاصيل', isHeader: true, bg: themeHints.thBg, fg: themeHints.thColor },
      ]);
      const seen = new Set();
      doc.querySelectorAll('h1, h2, h3, h4, p, li, .card, .highlight-box, .kpi').forEach((el) => {
        if (el.closest('table')) return;
        if (el.tagName === 'P' && el.closest('li, .card, .highlight-box')) return;
        const txt = cleanText(el.textContent);
        if (!txt || seen.has(txt)) return;
        seen.add(txt);
        const tag = el.tagName.toLowerCase();
        if (tag === 'h1' || tag === 'h2' || tag === 'h3' || tag === 'h4') {
          summaryRows.push([
            { text: txt, isHeader: false, bg: 'E2E8F0', fg: '0F172A', isBold: true },
            { text: '', isHeader: false, bg: 'E2E8F0', fg: '0F172A' },
          ]);
        } else {
          const colonIdx = txt.indexOf(':');
          if (colonIdx > 1 && colonIdx < 40) {
            summaryRows.push([
              { text: txt.slice(0, colonIdx).trim(), isHeader: false, bg: '', fg: '0F172A', isBold: true },
              { text: txt.slice(colonIdx + 1).trim(), isHeader: false, bg: '', fg: '1E293B' },
            ]);
          } else {
            summaryRows.push([
              { text: 'بند', isHeader: false, bg: '', fg: '475569' },
              { text: txt, isHeader: false, bg: '', fg: '1E293B' },
            ]);
          }
        }
      });
      if (summaryRows.length === 1) {
        summaryRows.push([
          { text: docTitle, isHeader: false, bg: '', fg: '0F172A' },
          { text: cleanText(doc.body?.textContent) || 'لا توجد بيانات', isHeader: false, bg: '', fg: '0F172A' },
        ]);
      }
      sheets.push({
        name: sanitizeSheetName('ملخص_البيانات', usedSheetNames, 1),
        rows: summaryRows,
        merges: [],
        maxCols: 2,
      });
    }

    // Build sharedStrings + custom styles (header color fill + zebra fill + bold)
    const sharedStrings = [];
    const sharedIndexMap = new Map();
    const getSharedStrIdx = (str) => {
      const key = String(str);
      if (sharedIndexMap.has(key)) return sharedIndexMap.get(key);
      const id = sharedStrings.length;
      sharedStrings.push(key);
      sharedIndexMap.set(key, id);
      return id;
    };

    const headerColor = normalizeHex(themeHints.thBg, '0F172A');
    const headerText = isLightHex(headerColor) ? '0F172A' : 'FFFFFF';

    // Styles:
    // 0: default body cell (wrapped, right-aligned, thin border)
    // 1: header cell (bold, colored headerBg fill, white/contrast text, centered, thin border)
    // 2: zebra even row (soft slate fill F8FAFC, wrapped, right-aligned, thin border)
    // 3: bold label cell (wrapped, bold, right-aligned, thin border)
    // 4: numeric body cell (centered, thin border)
    // 5: numeric zebra cell (centered, F8FAFC fill, thin border)
    const stylesXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <fonts count="3">
    <font><sz val="11"/><color rgb="FF0F172A"/><name val="Cairo"/></font>
    <font><b/><sz val="11"/><color rgb="FF${headerText}"/><name val="Cairo"/></font>
    <font><b/><sz val="11"/><color rgb="FF0F172A"/><name val="Cairo"/></font>
  </fonts>
  <fills count="5">
    <fill><patternFill patternType="none"/></fill>
    <fill><patternFill patternType="gray125"/></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FF${headerColor}"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFF8FAFC"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFE2E8F0"/></patternFill></fill>
  </fills>
  <borders count="2">
    <border><left/><right/><top/><bottom/><diagonal/></border>
    <border>
      <left style="thin"><color rgb="FFCBD5E1"/></left>
      <right style="thin"><color rgb="FFCBD5E1"/></right>
      <top style="thin"><color rgb="FFCBD5E1"/></top>
      <bottom style="thin"><color rgb="FFCBD5E1"/></bottom>
      <diagonal/>
    </border>
  </borders>
  <cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
  <cellXfs count="6">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="1" applyFont="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="center" wrapText="1" readingOrder="2"/></xf>
    <xf numFmtId="0" fontId="1" fillId="2" borderId="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1" readingOrder="2"/></xf>
    <xf numFmtId="0" fontId="0" fillId="3" borderId="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="center" wrapText="1" readingOrder="2"/></xf>
    <xf numFmtId="0" fontId="2" fillId="4" borderId="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="center" wrapText="1" readingOrder="2"/></xf>
    <xf numFmtId="0" fontId="0" fillId="0" borderId="1" applyFont="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
    <xf numFmtId="0" fontId="0" fillId="3" borderId="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
  </cellXfs>
</styleSheet>`;

    let totalRows = 0;
    const sheetXmlList = sheets.map((sh) => {
      const colWidths = new Array(sh.maxCols).fill(12);
      const rowXmls = sh.rows.map((row, rIdx) => {
        totalRows++;
        const isEvenData = rIdx > 0 && rIdx % 2 === 0;
        const cellsXml = row
          .map((cell, cIdx) => {
            const ref = `${colIndexToLetter(cIdx)}${rIdx + 1}`;
            const txt = String(cell.text || '');
            colWidths[cIdx] = Math.min(52, Math.max(colWidths[cIdx], txt.length + 5));

            if (!cell.isHeader && !cell.isBold) {
              const numVal = parseNumericValue(txt);
              if (numVal !== null) {
                const sIdx = isEvenData ? 5 : 4;
                return `<c r="${ref}" s="${sIdx}"><v>${numVal}</v></c>`;
              }
            }
            const sIdx = cell.isHeader ? 1 : cell.isBold ? 3 : isEvenData ? 2 : 0;
            const ssIdx = getSharedStrIdx(txt);
            return `<c r="${ref}" t="s" s="${sIdx}"><v>${ssIdx}</v></c>`;
          })
          .join('');
        const ht = rIdx === 0 ? '26' : '21';
        return `<row r="${rIdx + 1}" ht="${ht}" customHeight="1">${cellsXml}</row>`;
      });

      const colsXml = colWidths
        .map((w, idx) => `<col min="${idx + 1}" max="${idx + 1}" width="${w}" customWidth="1"/>`)
        .join('');

      const mergesXml = sh.merges.length
        ? `<mergeCells count="${sh.merges.length}">${sh.merges
            .map(
              (m) =>
                `<mergeCell ref="${colIndexToLetter(m.s.c)}${m.s.r + 1}:${colIndexToLetter(m.e.c)}${m.e.r + 1}"/>`
            )
            .join('')}</mergeCells>`
        : '';

      return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetViews><sheetView rightToLeft="1" workbookViewId="0"/></sheetViews>
  <sheetFormatPr defaultRowHeight="21"/>
  <cols>${colsXml}</cols>
  <sheetData>${rowXmls.join('')}</sheetData>
  ${mergesXml}
</worksheet>`;
    });

    const sstXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="${sharedStrings.length}" uniqueCount="${sharedStrings.length}">
${sharedStrings.map((s) => `<si><t xml:space="preserve">${escXml(s)}</t></si>`).join('')}
</sst>`;

    const workbookXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets>
    ${sheets
      .map((sh, i) => `<sheet name="${escXml(sh.name)}" sheetId="${i + 1}" r:id="rId${i + 1}"/>`)
      .join('')}
  </sheets>
</workbook>`;

    const wbRelsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  ${sheets
    .map(
      (_sh, i) =>
        `<Relationship Id="rId${i + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet${i + 1}.xml"/>`
    )
    .join('')}
  <Relationship Id="rId${sheets.length + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
  <Relationship Id="rId${sheets.length + 2}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/>
</Relationships>`;

    const contentTypesXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
  <Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>
  ${sheets
    .map(
      (_sh, i) =>
        `<Override PartName="/xl/worksheets/sheet${i + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`
    )
    .join('')}
</Types>`;

    const rootRelsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>`;

    const entries = [
      { name: '[Content_Types].xml', data: contentTypesXml },
      { name: '_rels/.rels', data: rootRelsXml },
      { name: 'xl/workbook.xml', data: workbookXml },
      { name: 'xl/_rels/workbook.xml.rels', data: wbRelsXml },
      { name: 'xl/styles.xml', data: stylesXml },
      { name: 'xl/sharedStrings.xml', data: sstXml },
      ...sheetXmlList.map((xml, i) => ({ name: `xl/worksheets/sheet${i + 1}.xml`, data: xml })),
    ];

    const zipBytes = buildZipUint8(entries);
    const blob = new Blob([zipBytes], {
      type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    });
    const filename = sanitizeFilename(opts.filename || docTitle, 'xlsx');
    const elapsedMs = Math.max(1, Math.round(performance.now() - t0));

    return {
      blob,
      filename,
      sheetsCount: sheets.length,
      rowsCount: totalRows,
      wordCount: cleanText(doc.body?.textContent).split(/\s+/).filter(Boolean).length,
      elapsedMs,
    };
  }

  // ================= 4. Local Fast & Accurate HTML -> Word (.docx) =================
  function decodeBase64DataUrl(dataUrl) {
    const m = String(dataUrl || '').match(/^data:image\/(png|jpeg|jpg|gif|webp);base64,(.+)$/i);
    if (!m) return null;
    try {
      const ext = m[1].toLowerCase() === 'jpg' ? 'jpeg' : m[1].toLowerCase();
      const binStr = atob(m[2]);
      const bytes = new Uint8Array(binStr.length);
      for (let i = 0; i < binStr.length; i++) bytes[i] = binStr.charCodeAt(i);
      return { ext, bytes };
    } catch {
      return null;
    }
  }

  function convertHtmlToWordBlob(html, options) {
    const t0 = performance.now();
    const opts = options || {};
    const doc = new DOMParser().parseFromString(String(html || ''), 'text/html');
    const themeHints = parseCssThemeHints(doc);
    doc.querySelectorAll('script, noscript, template').forEach((n) => n.remove());

    const font = String(opts.fontFamily || 'Cairo').trim() || 'Cairo';
    const fontSizePt = Math.max(8, Math.min(28, Number(opts.fontSizePt) || 12));
    const halfPts = Math.round(fontSizePt * 2);
    const marginInches = Math.max(0.3, Math.min(2.5, Number(opts.marginInches) || 1.0));
    const marginTwips = Math.round(marginInches * 1440);
    const rtl = opts.rtl !== false;

    const docTitle =
      cleanText(doc.querySelector('title')?.textContent) ||
      cleanText(doc.querySelector('h1')?.textContent) ||
      'مستند Word احترافي';

    const mediaFiles = [];
    const bodyXmlParts = [];
    const seenTexts = new Set();

    const makePPr = ({
      align = rtl ? 'right' : 'left',
      before = 0,
      after = 120,
      fillHex = '',
      borderHex = '',
      borderSide = 'right',
    } = {}) => {
      const jcVal = align === 'center' ? 'center' : align === 'left' ? 'left' : 'right';
      const bidiXml = rtl ? '<w:bidi/>' : '';
      const pBdr = borderHex
        ? `<w:pBdr><w:${borderSide} w:val="single" w:sz="24" w:space="8" w:color="${borderHex}"/></w:pBdr>`
        : '';
      const shd = fillHex ? `<w:shd w:val="clear" w:color="auto" w:fill="${fillHex}"/>` : '';
      return `<w:pPr>${bidiXml}${pBdr}${shd}<w:spacing w:before="${before}" w:after="${after}" w:line="276" w:lineRule="auto"/><w:jc w:val="${jcVal}"/></w:pPr>`;
    };

    const makeRun = (text, { bold = false, size = halfPts, color = '0F172A' } = {}) => {
      const rtlRun = rtl ? '<w:rtl/>' : '';
      const boldXml = bold ? '<w:b/><w:bCs/>' : '';
      const colXml = color ? `<w:color w:val="${color}"/>` : '';
      return `<w:r><w:rPr><w:rFonts w:ascii="${escXml(font)}" w:hAnsi="${escXml(font)}" w:cs="${escXml(font)}" w:eastAsia="${escXml(font)}"/>${boldXml}${colXml}<w:sz w:val="${size}"/><w:szCs w:val="${size}"/>${rtlRun}</w:rPr><w:t xml:space="preserve">${escXml(text)}</w:t></w:r>`;
    };

    const pushParagraph = (text, styleOpts) => {
      const clean = cleanText(text);
      if (!clean) return;
      bodyXmlParts.push(`<w:p>${makePPr(styleOpts)}${makeRun(clean, styleOpts)}</w:p>`);
    };

    const pushImage = (imgEl) => {
      const decoded = decodeBase64DataUrl(imgEl.getAttribute('src') || '');
      if (!decoded || decoded.bytes.length < 100) return;
      const imgIdx = mediaFiles.length + 1;
      const rId = `rIdImg${imgIdx}`;
      const filename = `image${imgIdx}.${decoded.ext}`;
      mediaFiles.push({ rId, filename, ext: decoded.ext, bytes: decoded.bytes });

      const attrW = parseInt(imgEl.getAttribute('width') || '520', 10) || 520;
      const clampedPx = Math.max(120, Math.min(560, attrW));
      const cx = clampedPx * 9525;
      const cy = Math.round(clampedPx * 0.56) * 9525;

      bodyXmlParts.push(`<w:p>${makePPr({ align: 'center', before: 80, after: 140 })}<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"><wp:extent cx="${cx}" cy="${cy}"/><wp:docPr id="${imgIdx}" name="${escXml(filename)}"/><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:nvPicPr><pic:cNvPr id="${imgIdx}" name="${escXml(filename)}"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="${rId}" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>`);
    };

    const pushTable = (tblEl) => {
      const grid = extractTableGrid(tblEl, themeHints);
      if (!grid.rows.length || grid.maxCols === 0) return;
      const colPct = Math.floor(5000 / Math.max(1, grid.maxCols));
      const tblBorders = `<w:tblBorders><w:top w:val="single" w:sz="6" w:space="0" w:color="94A3B8"/><w:bottom w:val="single" w:sz="6" w:space="0" w:color="94A3B8"/><w:left w:val="single" w:sz="6" w:space="0" w:color="94A3B8"/><w:right w:val="single" w:sz="6" w:space="0" w:color="94A3B8"/><w:insideH w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/><w:insideV w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/></w:tblBorders>`;
      const tblMar = `<w:tblCellMar><w:top w:w="90" w:type="dxa"/><w:bottom w:w="90" w:type="dxa"/><w:left w:w="120" w:type="dxa"/><w:right w:w="120" w:type="dxa"/></w:tblCellMar>`;
      const bidiVisual = rtl ? '<w:bidiVisual/>' : '';

      const rowsXml = grid.rows
        .map((row, rIdx) => {
          const isEven = rIdx > 0 && rIdx % 2 === 0;
          const tcs = row
            .map((cell) => {
              const fillHex = cell.isHeader
                ? normalizeHex(cell.bg || themeHints.thBg, '0F172A')
                : cell.bg
                  ? normalizeHex(cell.bg, '')
                  : isEven
                    ? 'F8FAFC'
                    : 'FFFFFF';
              const fgHex = cell.isHeader
                ? normalizeHex(cell.fg, isLightHex(fillHex) ? '0F172A' : 'FFFFFF')
                : normalizeHex(cell.fg, '0F172A');
              const shdXml = fillHex ? `<w:shd w:val="clear" w:color="auto" w:fill="${fillHex}"/>` : '';
              return `<w:tc><w:tcPr><w:tcW w:w="${colPct}" w:type="pct"/>${shdXml}<w:vAlign w:val="center"/></w:tcPr><w:p>${makePPr({ align: cell.isHeader ? 'center' : (rtl ? 'right' : 'left'), before: 20, after: 20 })}${makeRun(cell.text, { bold: cell.isHeader, size: Math.max(18, halfPts - 2), color: fgHex })}</w:p></w:tc>`;
            })
            .join('');
          return `<w:tr>${cellTrHeader(rIdx)}${tcs}</w:tr>`;
        })
        .join('');

      bodyXmlParts.push(`<w:tbl><w:tblPr><w:tblW w:w="5000" w:type="pct"/>${bidiVisual}${tblBorders}${tblMar}</w:tblPr>${rowsXml}</w:tbl>`);
      bodyXmlParts.push(`<w:p>${makePPr({ after: 100 })}</w:p>`);
    };

    function cellTrHeader(rIdx) {
      return rIdx === 0 ? '<w:trPr><w:tblHeader/></w:trPr>' : '';
    }

    // Track whether we already output a top heading/banner
    let emittedBanner = false;
    const elements = doc.querySelectorAll(
      '.header-banner, .slide.cover, h1, h2, h3, h4, .highlight-box, .card, .kpi, blockquote, ul, ol, table, img, p'
    );

    elements.forEach((el) => {
      if (el.closest('table') && el.tagName !== 'TABLE') return;
      if (el.closest('.header-banner, .slide.cover, .highlight-box, .card, .kpi, blockquote') &&
          !el.matches('.header-banner, .slide.cover, .highlight-box, .card, .kpi, blockquote, table, img')) {
        return;
      }
      if (el.tagName === 'P' && el.closest('li')) return;

      const tag = el.tagName.toLowerCase();

      if (el.classList.contains('header-banner') || el.classList.contains('slide')) {
        emittedBanner = true;
        const st = extractInlineStyleColors(el, themeHints.bannerBg, 'FFFFFF', themeHints.boxBorder);
        const fillHex = el.classList.contains('cover') || el.classList.contains('header-banner') ? st.bg : 'FFFFFF';
        const fgHex = isLightHex(fillHex) ? '0F172A' : 'FFFFFF';
        const hTxt = cleanText(el.querySelector('h1, h2')?.textContent);
        const pTxt = cleanText(el.querySelector('h3, p')?.textContent);
        if (hTxt && !seenTexts.has(hTxt)) {
          seenTexts.add(hTxt);
          pushParagraph(hTxt, { align: 'center', before: 140, after: pTxt ? 40 : 160, bold: true, size: halfPts + 10, color: fgHex, fillHex });
        }
        if (pTxt && pTxt !== hTxt && !seenTexts.has(pTxt)) {
          seenTexts.add(pTxt);
          pushParagraph(pTxt, { align: 'center', before: 0, after: 160, size: halfPts, color: fgHex, fillHex });
        }
        return;
      }

      if (el.classList.contains('highlight-box') || el.classList.contains('card') || el.classList.contains('kpi') || tag === 'blockquote') {
        const st = extractInlineStyleColors(el, themeHints.boxBg, '1E293B', themeHints.boxBorder);
        const cTitle = cleanText(el.querySelector('h2, h3, h4, strong')?.textContent);
        const fullTxt = cleanText(el.textContent);
        if (cTitle && fullTxt.startsWith(cTitle) && fullTxt.length > cTitle.length + 2) {
          const rest = fullTxt.slice(cTitle.length).replace(/^[:\s-]+/, '');
          pushParagraph(cTitle, { bold: true, size: halfPts + 2, color: st.border || '1E40AF', fillHex: st.bg, borderHex: st.border, before: 120, after: 40 });
          pushParagraph(rest, { size: halfPts, color: st.fg, fillHex: st.bg, borderHex: st.border, before: 0, after: 140 });
        } else if (fullTxt && !seenTexts.has(fullTxt)) {
          seenTexts.add(fullTxt);
          pushParagraph(fullTxt, { size: halfPts, color: st.fg, fillHex: st.bg, borderHex: st.border, before: 100, after: 140 });
        }
        return;
      }

      if (tag === 'h1' || tag === 'h2' || tag === 'h3' || tag === 'h4') {
        const txt = cleanText(el.textContent);
        if (!txt || seenTexts.has(txt)) return;
        seenTexts.add(txt);
        const st = extractInlineStyleColors(el, '', themeHints.headingColor, '');
        const szAdd = tag === 'h1' ? 10 : tag === 'h2' ? 6 : 3;
        pushParagraph(txt, {
          align: st.align || (tag === 'h1' ? 'center' : (rtl ? 'right' : 'left')),
          bold: true,
          size: halfPts + szAdd,
          color: st.fg || themeHints.headingColor,
          before: 180,
          after: 100,
        });
      } else if (tag === 'table') {
        pushTable(el);
      } else if (tag === 'img') {
        pushImage(el);
      } else if (tag === 'ul' || tag === 'ol') {
        const isOrdered = tag === 'ol';
        let liNum = 1;
        el.querySelectorAll(':scope > li').forEach((li) => {
          const txt = cleanText(li.textContent);
          if (!txt || seenTexts.has(txt)) return;
          seenTexts.add(txt);
          const prefix = isOrdered ? `${liNum++}. ` : '• ';
          pushParagraph(prefix + txt, { size: halfPts, color: '1E293B', before: 20, after: 80 });
        });
      } else if (tag === 'p') {
        const txt = cleanText(el.textContent);
        if (!txt || seenTexts.has(txt)) return;
        seenTexts.add(txt);
        const st = extractInlineStyleColors(el, '', '1E293B', '');
        pushParagraph(txt, { align: st.align || (rtl ? 'right' : 'left'), size: halfPts, color: st.fg || '1E293B', before: 40, after: 110 });
      }
    });

    if (!bodyXmlParts.length) {
      if (!emittedBanner && docTitle) {
        pushParagraph(docTitle, { align: 'center', bold: true, size: halfPts + 8, color: '1E3A8A', after: 180 });
      }
      const fallbackTxt = cleanText(doc.body?.textContent) || docTitle;
      pushParagraph(fallbackTxt, { size: halfPts, color: '0F172A', after: 120 });
    }

    const documentXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <w:body>
    ${bodyXmlParts.join('')}
    <w:sectPr>
      <w:pgSz w:w="11906" w:h="16838"/>
      <w:pgMar w:top="${marginTwips}" w:right="${marginTwips}" w:bottom="${marginTwips}" w:left="${marginTwips}" w:header="708" w:footer="708" w:gutter="0"/>
      ${rtl ? '<w:bidi/>' : ''}
    </w:sectPr>
  </w:body>
</w:document>`;

    const docRelsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  ${mediaFiles
    .map(
      (m) =>
        `<Relationship Id="${m.rId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/${m.filename}"/>`
    )
    .join('')}
</Relationships>`;

    const contentTypesXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Default Extension="png" ContentType="image/png"/>
  <Default Extension="jpeg" ContentType="image/jpeg"/>
  <Default Extension="gif" ContentType="image/gif"/>
  <Default Extension="webp" ContentType="image/webp"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
</Types>`;

    const rootRelsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>`;

    const entries = [
      { name: '[Content_Types].xml', data: contentTypesXml },
      { name: '_rels/.rels', data: rootRelsXml },
      { name: 'word/document.xml', data: documentXml },
      { name: 'word/_rels/document.xml.rels', data: docRelsXml },
      ...mediaFiles.map((m) => ({ name: `word/media/${m.filename}`, data: m.bytes })),
    ];

    const zipBytes = buildZipUint8(entries);
    const blob = new Blob([zipBytes], {
      type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
    });
    const filename = sanitizeFilename(opts.filename || docTitle, 'docx');
    const elapsedMs = Math.max(1, Math.round(performance.now() - t0));
    const tablesCount = doc.querySelectorAll('table').length;
    const pagesEst = Math.max(1, Math.ceil(bodyXmlParts.length / 18));

    return {
      blob,
      filename,
      pagesEst,
      blocksCount: bodyXmlParts.length,
      tablesCount,
      imagesCount: mediaFiles.length,
      wordCount: cleanText(doc.body?.textContent).split(/\s+/).filter(Boolean).length,
      elapsedMs,
    };
  }

  function triggerInstantDownload(blob, filename) {
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.style.display = 'none';
    a.href = url;
    a.download = filename;
    document.body.appendChild(a);
    a.click();
    setTimeout(() => {
      try {
        document.body.removeChild(a);
      } catch (_) {}
    }, 1200);
    return url;
  }

  global.LocalHtmlConverter = {
    convertHtmlToExcelBlob,
    convertHtmlToWordBlob,
    triggerInstantDownload,
    buildZipUint8,
  };
})(typeof window !== 'undefined' ? window : globalThis);
