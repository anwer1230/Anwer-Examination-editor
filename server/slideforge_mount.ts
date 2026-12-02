import crypto from 'crypto';
import type { Express, NextFunction, Request, Response } from 'express';
import fs from 'fs';
import { createRequire } from 'module';
import path from 'path';
import { spawn } from 'child_process';
import { fileURLToPath } from 'url';
import { extractFileContent } from './studio_engine.ts';

import * as cheerio from 'cheerio';

const require = createRequire(import.meta.url);
const JSZip = require('jszip');
const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);
const ROOT_DIR = path.resolve(__dirname, '..');

const { palettes, normalizeCustomTheme, paletteFor, extractTheme } = require('../slideforge/theme-utils.js');
const { createPptx } = require('../slideforge/pptx-builder.js');
const { CanvaClient } = require('../slideforge/canva-connect.js');
const { handleCanvaRoute } = require('../slideforge/canva-routes.js');

const SLIDEFORGE_PUBLIC = path.join(ROOT_DIR, 'public', 'slideforge');
const SLIDEFORGE_OUT = path.join(ROOT_DIR, 'data', 'slideforge_generated');
const MAX_BODY = 48 * 1024 * 1024;
const CLEANUP_TTL_MS = 2 * 60 * 60 * 1000;

fs.mkdirSync(SLIDEFORGE_OUT, { recursive: true });
const canva = new CanvaClient();

function cleanupGenerated(): void {
  try {
    const now = Date.now();
    for (const entry of fs.readdirSync(SLIDEFORGE_OUT, { withFileTypes: true })) {
      const fullPath = path.join(SLIDEFORGE_OUT, entry.name);
      try {
        const st = fs.statSync(fullPath);
        if (now - st.mtimeMs > CLEANUP_TTL_MS) {
          fs.rmSync(fullPath, { recursive: true, force: true });
        }
      } catch {
        // ignore individual entry errors
      }
    }
  } catch {
    // ignore cleanup scan errors
  }
}

cleanupGenerated();
setInterval(cleanupGenerated, 30 * 60 * 1000).unref();

const SLIDEFORGE_MIME: Record<string, string> = {
  '.html': 'text/html; charset=utf-8',
  '.css': 'text/css; charset=utf-8',
  '.js': 'application/javascript; charset=utf-8',
  '.json': 'application/json; charset=utf-8',
  '.svg': 'image/svg+xml',
  '.ico': 'image/x-icon',
};

function send(res: Response, status: number, data: unknown, headers: Record<string, string> = {}) {
  res.writeHead(status, {
    'Content-Type': typeof data === 'string' ? 'text/plain; charset=utf-8' : 'application/json; charset=utf-8',
    'Cache-Control': 'no-store',
    ...headers,
  });
  res.end(typeof data === 'string' ? data : JSON.stringify(data));
}

function readBody(req: Request): Promise<string> {
  return new Promise((resolve, reject) => {
    const chunks: Buffer[] = [];
    let n = 0;
    let failed = false;
    req.on('data', (c: Buffer) => {
      n += c.length;
      if (n > MAX_BODY) {
        if (!failed) reject(new Error('إجمالي حجم الملفات والمحتوى أكبر من الحد المسموح (48MB).'));
        failed = true;
        return;
      }
      if (!failed) chunks.push(c);
    });
    req.on('end', () => {
      if (!failed) resolve(Buffer.concat(chunks).toString('utf8'));
    });
    req.on('error', (e) => {
      if (!failed) reject(e);
    });
  });
}

function safeName(v: unknown): string {
  return (
    String(v || 'presentation')
      .replace(/[^\w\u0600-\u06FF-]+/g, '-')
      .replace(/^-+|-+$/g, '')
      .slice(0, 65) || 'presentation'
  );
}

interface SlideforgeSlide {
  type?: string;
  layout?: string;
  title: string;
  subtitle?: string;
  bullets?: string[];
  code?: string;
  note?: string;
  table?: {
    headers?: string[];
    rows?: string[][];
  };
  chart?: {
    type?: string;
    title?: string;
    labels?: string[];
    values?: number[];
  };
  keywords?: string[];
  visual_data?: string;
  visual?: string;
}

function validateDeck(input: unknown): SlideforgeSlide[] {
  const obj = input as { slides?: unknown };
  const slides = Array.isArray(input) ? input : obj?.slides;
  if (!Array.isArray(slides) || !slides.length || slides.length > 30) {
    throw Error('يجب أن يحتوي العرض على شريحة واحدة إلى 30 شريحة.');
  }
  for (const [i, s] of slides.entries()) {
    if (!s || typeof s !== 'object' || typeof (s as SlideforgeSlide).title !== 'string') {
      throw Error(`عنوان الشريحة ${i + 1} غير صالح.`);
    }
    const slide = s as SlideforgeSlide;
    if (slide.bullets !== undefined && (!Array.isArray(slide.bullets) || slide.bullets.some((x) => typeof x !== 'string'))) {
      throw Error(`نقاط الشريحة ${i + 1} غير صالحة.`);
    }
    if (slide.code !== undefined && typeof slide.code !== 'string') {
      throw Error(`كتلة الكود في الشريحة ${i + 1} غير صالحة.`);
    }
    if (slide.note !== undefined && typeof slide.note !== 'string') {
      throw Error(`الملاحظة السفلية في الشريحة ${i + 1} غير صالحة.`);
    }
    if (slide.table !== undefined) {
      if (!slide.table || typeof slide.table !== 'object') {
        throw Error(`بيانات الجدول في الشريحة ${i + 1} غير صالحة.`);
      }
      if (slide.table.headers !== undefined && (!Array.isArray(slide.table.headers) || slide.table.headers.some((h) => typeof h !== 'string'))) {
        throw Error(`عناوين الجدول في الشريحة ${i + 1} غير صالحة.`);
      }
      if (
        slide.table.rows !== undefined &&
        (!Array.isArray(slide.table.rows) ||
          slide.table.rows.some((r) => !Array.isArray(r) || r.some((cell) => typeof cell !== 'string')))
      ) {
        throw Error(`صفوف الجدول في الشريحة ${i + 1} غير صالحة.`);
      }
    }
    if (slide.chart !== undefined) {
      if (!slide.chart || typeof slide.chart !== 'object') {
        throw Error(`بيانات الرسم البياني في الشريحة ${i + 1} غير صالحة.`);
      }
      if (slide.chart.labels !== undefined && !Array.isArray(slide.chart.labels)) {
        throw Error(`تسميات الرسم البياني في الشريحة ${i + 1} غير صالحة.`);
      }
      if (slide.chart.values !== undefined && !Array.isArray(slide.chart.values)) {
        throw Error(`قيم الرسم البياني في الشريحة ${i + 1} غير صالحة.`);
      }
    }
  }
  return slides as SlideforgeSlide[];
}

function stripHtml(s: string): string {
  return String(s || '')
    .replace(/<script\b[^>]*>[\s\S]*?<\/script>/gi, ' ')
    .replace(/<style\b[^>]*>[\s\S]*?<\/style>/gi, ' ')
    .replace(/<[^>]+>/g, ' ')
    .replace(/&#(x[0-9a-f]+|[0-9]+);?/gi, (_, n: string) => {
      const c = n[0].toLowerCase() === 'x' ? parseInt(n.slice(1), 16) : parseInt(n, 10);
      return Number.isFinite(c) && c >= 0 && c <= 0x10ffff ? String.fromCodePoint(c) : ' ';
    })
    .replace(/&([a-z]+);/gi, (m: string, n: string) => {
      const map: Record<string, string> = {
        amp: '&',
        lt: '<',
        gt: '>',
        quot: '"',
        apos: "'",
        nbsp: ' ',
        mdash: '—',
        ndash: '–',
        copy: '©',
        reg: '®',
        hellip: '…',
        lsquo: '‘',
        rsquo: '’',
        ldquo: '“',
        rdquo: '”',
        bull: '•',
        middot: '·',
        euro: '€',
      };
      return map[n.toLowerCase()] ?? m;
    })
    .replace(/[ \t]+/g, ' ')
    .trim();
}

function htmlToText(html: string): string {
  let src = String(html || '')
    .replace(/<!--[\s\S]*?-->/g, ' ')
    .replace(/<script\b[^>]*>[\s\S]*?<\/script>/gi, ' ')
    .replace(/<style\b[^>]*>[\s\S]*?<\/style>/gi, ' ');
  src = src
    .replace(/<(h[1-6]|p|li|tr|blockquote|section|article|br)\b[^>]*>/gi, '\n')
    .replace(/<\/(h[1-6]|p|li|tr|blockquote|section|article)\s*>/gi, '\n');
  return stripHtml(src).replace(/\n\s*\n\s*\n/g, '\n\n').trim();
}

function fallbackDeck(raw: string, source = 'text', targetSlides = 8): SlideforgeSlide[] {
  const blocks = String(raw || '')
    .replace(/\f/g, '\n\n')
    .split(/\n\s*\n/)
    .map((x) => x.trim())
    .filter(Boolean);
  const first = (blocks[0] || '').split('\n')[0].trim();
  const title = first && first.length < 100 ? first : source === 'pdf' ? 'عرض من ملف PDF' : 'عرض جديد';
  const body = (first && first.length < 100 ? blocks.slice(1) : blocks).join('\n').trim();
  const slides: SlideforgeSlide[] = [{ type: 'cover', title, subtitle: 'من الفكرة إلى عرض تقديمي واضح' }];
  if (!body) return slides;
  const limit = Math.max(1, Math.min(19, Number(targetSlides) - 1 || 1));
  let units = body
    .split(/\n+|(?<=[.!?؟])\s+|(?<=[،,؛;])\s+/)
    .map((x) => x.replace(/^[-*•\d.)]+\s*/, '').trim())
    .filter(Boolean);
  if (units.length < limit) {
    const words = body.split(/\s+/).filter(Boolean);
    if (words.length >= limit) {
      units = [];
      const size = Math.ceil(words.length / limit);
      for (let i = 0; i < words.length; i += size) units.push(words.slice(i, i + size).join(' '));
    }
  }
  const count = Math.min(limit, units.length);
  for (let i = 0; i < count; i++) {
    const start = Math.floor((i * units.length) / count);
    const end = Math.floor(((i + 1) * units.length) / count);
    slides.push({ title: `المحور ${i + 1}`, subtitle: '', bullets: units.slice(start, end).slice(0, 5) });
  }
  return slides.slice(0, Math.min(20, Number(targetSlides) || 8));
}

function safeParseJson(text: string): { slides: SlideforgeSlide[] } {
  const s = String(text || '')
    .trim()
    .replace(/^```(?:json)?\s*/i, '')
    .replace(/\s*```$/, '');
  try {
    return JSON.parse(s);
  } catch {
    // ignore and try substring
  }
  const i = s.indexOf('{');
  const j = s.lastIndexOf('}');
  if (i >= 0 && j > i) return JSON.parse(s.slice(i, j + 1));
  throw Error('تعذّر قراءة مخطط الشرائح الذي أنشأه النموذج.');
}

async function requestAiDeck(raw: string, source: string, template: string, targetSlides: number): Promise<SlideforgeSlide[]> {
  if (!process.env.MANUS_API_URL || !process.env.MANUS_API_KEY) throw Error('منشئ الذكاء الاصطناعي غير متاح');
  const base = process.env.MANUS_API_URL.replace(/\/$/, '');
  const modelResponse = await fetch(`${base}/v1/models`, {
    headers: { Authorization: `Bearer ${process.env.MANUS_API_KEY}` },
    signal: AbortSignal.timeout(12000),
  });
  if (!modelResponse.ok) throw Error('قائمة نماذج الذكاء الاصطناعي غير متاحة');
  const catalog = (await modelResponse.json()) as { data?: Array<{ id?: string; name?: string }>; models?: Array<{ id?: string; name?: string }> };
  const models = catalog.data || catalog.models || [];
  const preferred = models.map((item) => item.id || item.name || '').find((id) => /gpt-(4|5)|claude|gemini/i.test(id)) || models[0]?.id;
  if (!preferred) throw Error('لا يوجد نموذج متاح لتنظيم الشرائح');
  const prompt = `أنت محرر عروض تقديمية محترف وخبير بالعربية والإنجليزية. حوّل النص المصدر إلى عرض واضح وأمين للمصدر ومتوازن بصريًا. أنشئ بالضبط ${targetSlides} شرائح، مع احتساب شريحة الغلاف ضمن العدد. حافظ على نصوص المصدر ولغته قدر الإمكان ولا تخترع بيانات أو أرقامًا أو أمثلة غير موجودة. وزع المعلومات المتاحة على العدد المطلوب دون تكرار، واستخدم عناوين قصيرة ووصفًا مقتضبًا و2-5 نقاط لكل شريحة كلما سمحت المادة. إذا كانت المادة شديدة القِصر فلا تحشوها بتكرار، وأخرج أقل عدد ممكن بدل التضليل. اجعل شريحة الغلاف أولًا. أضف keywords إن وجدت. اجعل title وbullets بلغة المصدر واتجاهها الطبيعي دون ترجمة اعتباطية. أخرج JSON فقط بالشكل {"slides":[{"type":"cover","title":"...","subtitle":"..."},{"title":"...","subtitle":"...","bullets":["..."],"keywords":["..."]}]}. مصدر المادة: ${source}. هوية القالب: ${template}. الحد الأقصى 20 شريحة.\nالمحتوى:\n${String(raw).slice(0, 45000)}`;
  const response = await fetch(`${base}/v1/chat/completions`, {
    method: 'POST',
    headers: {
      Authorization: `Bearer ${process.env.MANUS_API_KEY}`,
      'Content-Type': 'application/json',
    },
    body: JSON.stringify({
      model: preferred,
      temperature: 0.35,
      max_tokens: 6500,
      messages: [{ role: 'user', content: prompt }],
    }),
    signal: AbortSignal.timeout(40000),
  });
  if (!response.ok) throw Error('تعذّر ترتيب المحتوى بواسطة الذكاء الاصطناعي');
  const result = (await response.json()) as { error?: { message?: string }; choices?: Array<{ message?: { content?: string } }> };
  if (result.error) throw Error(result.error.message || 'تعذّر إنشاء الشرائح');
  const content = result.choices?.[0]?.message?.content;
  if (!content) throw Error('لم يرجع النموذج شرائح');
  const deck = safeParseJson(content).slides;
  validateDeck(deck);
  if (deck.length > targetSlides) return deck.slice(0, targetSlides);
  return deck;
}

function runPdfWithPoppler(file: string): Promise<string> {
  return new Promise((resolve, reject) => {
    const c = spawn('pdftotext', ['-layout', file, '-']);
    let out = '';
    let err = '';
    c.stdout.on('data', (x) => {
      out += x;
    });
    c.stderr.on('data', (x) => {
      err += x;
    });
    c.on('error', reject);
    c.on('close', (code) => (code === 0 ? resolve(out) : reject(Error(err || 'تعذّر استخراج النص من PDF.'))));
  });
}

async function runPdf(file: string): Promise<string> {
  try {
    return await runPdfWithPoppler(file);
  } catch {
    const buf = fs.readFileSync(file);
    const extracted = await extractFileContent(buf, 'document.pdf');
    return extracted.full_text || '';
  }
}

function imageModels() {
  const base = process.env.MANUS_API_URL || '';
  return fetch(`${base.replace(/\/$/, '')}/images.v1.ImageService/ListModels`, {
    method: 'POST',
    headers: {
      Authorization: `Bearer ${process.env.MANUS_API_KEY}`,
      'Content-Type': 'application/json',
      'connect-protocol-version': '1',
    },
    body: '{}',
    signal: AbortSignal.timeout(12000),
  }).then((r) => (r.ok ? r.json() : Promise.reject(Error('image models unavailable'))));
}

async function generateVisual(prompt: string): Promise<string | null> {
  if (!process.env.MANUS_API_URL || !process.env.MANUS_API_KEY) return null;
  try {
    const catalog = (await imageModels()) as { models?: Array<{ model?: string }> };
    const models = catalog.models || [];
    const model = models[0]?.model;
    if (!model) return null;
    const base = process.env.MANUS_API_URL.replace(/\/$/, '');
    const r = await fetch(`${base}/images.v1.ImageService/GenerateImage`, {
      method: 'POST',
      headers: {
        Authorization: `Bearer ${process.env.MANUS_API_KEY}`,
        'Content-Type': 'application/json',
        'connect-protocol-version': '1',
      },
      body: JSON.stringify({ model, prompt, quality: 'medium' }),
      signal: AbortSignal.timeout(60000),
    });
    if (!r.ok) return null;
    const d = (await r.json()) as { image?: { b64Json?: string; mimeType?: string; url?: string } };
    const img = d.image;
    if (img?.b64Json) return `data:${img.mimeType || 'image/png'};base64,${img.b64Json}`;
    if (img?.url) {
      const downloaded = await fetch(img.url, { signal: AbortSignal.timeout(18000) });
      if (downloaded.ok) {
        const b = Buffer.from(await downloaded.arrayBuffer());
        if (b.length < 5 * 1024 * 1024) {
          return `data:${downloaded.headers.get('content-type') || 'image/png'};base64,${b.toString('base64')}`;
        }
      }
    }
  } catch {
    // ignore visual errors
  }
  return null;
}

async function addVisuals(slides: SlideforgeSlide[], theme = palettes.azure) {
  const eligible = slides.map((s, i) => ({ s, i })).filter((x) => x.i > 0);
  const targets = eligible.slice(0, Math.min(3, eligible.length));
  await Promise.all(
    targets.map(async ({ s }) => {
      const subject = [s.title, ...(s.keywords || []), ...(s.bullets || []).slice(0, 2)].filter(Boolean).join(', ');
      const image = await generateVisual(
        `Create a polished presentation illustration about: ${subject}. Flat editorial vector artwork, elegant abstract editorial motif, harmonious palette based on #${theme.bg}, #${theme.accent}, and #${theme.soft}, ample clean negative space, no text or lettering, 16:9 slide visual.`
      );
      if (image) s.visual_data = image;
    })
  );
}

function serveSlideforgeStatic(res: Response, relativePath: string) {
  const file = path.resolve(SLIDEFORGE_PUBLIC, relativePath);
  if (!file.startsWith(SLIDEFORGE_PUBLIC + path.sep)) return send(res, 403, 'Forbidden');
  fs.stat(file, (err, st) => {
    if (err || !st.isFile()) return send(res, 404, 'Not found');
    const ext = path.extname(file);
    res.writeHead(200, {
      'Content-Type': SLIDEFORGE_MIME[ext] || 'application/octet-stream',
      'Cache-Control': ['.html', '.js', '.css', '.json'].includes(ext) ? 'no-cache' : 'public, max-age=3600',
    });
    fs.createReadStream(file).pipe(res);
  });
}

function downloadSlideforgeFile(res: Response, pathname: string) {
  const part = pathname.split('/').filter(Boolean);
  if (part.length !== 3) return send(res, 404, 'Not found');
  const file = path.resolve(SLIDEFORGE_OUT, part[1], part[2]);
  if (!file.startsWith(SLIDEFORGE_OUT + path.sep)) return send(res, 403, 'Forbidden');
  fs.stat(file, (err, st) => {
    if (err || !st.isFile()) return send(res, 404, 'الملف غير موجود أو انتهت صلاحيته.');
    const ext = path.extname(file);
    const type =
      ext === '.pptx'
        ? 'application/vnd.openxmlformats-officedocument.presentationml.presentation'
        : 'application/json; charset=utf-8';
    const filename = path.basename(file);
    const fallback = filename.replace(/[^\x20-\x7E]/g, '_').replace(/["\\]/g, '_');
    res.writeHead(200, {
      'Content-Type': type,
      'Content-Disposition': `attachment; filename="${fallback}"; filename*=UTF-8''${encodeURIComponent(filename)}`,
      'Cache-Control': 'no-store',
    });
    fs.createReadStream(file).pipe(res);
  });
}

function detectTextDir(text: string): 'rtl' | 'ltr' {
  const ar = (text.match(/[\u0600-\u06FF]/g) || []).length;
  const en = (text.match(/[A-Za-z]/g) || []).length;
  if (ar === 0) return 'ltr';
  return ar >= en * 0.45 ? 'rtl' : 'ltr';
}

function resolveZipTarget(baseDir: string, target: string): string {
  const joined = path.posix.normalize(path.posix.join(baseDir, target));
  return joined.replace(/^\/+/, '');
}

const IMAGE_MIME_BY_EXT: Record<string, string> = {
  '.png': 'image/png',
  '.jpg': 'image/jpeg',
  '.jpeg': 'image/jpeg',
  '.gif': 'image/gif',
  '.webp': 'image/webp',
  '.svg': 'image/svg+xml',
};

async function parsePptxForViewer(buffer: Buffer, fileName: string) {
  if (buffer.length < 128 || buffer.length > 25 * 1024 * 1024) {
    throw Error('حجم ملف PowerPoint يجب أن يكون أقل من 25 ميغابايت.');
  }
  const zip = await JSZip.loadAsync(buffer, { checkCRC32: false, createFolders: false });
  if (!zip.file('[Content_Types].xml') || !zip.file('ppt/presentation.xml')) {
    throw Error('الملف المرفوع ليس ملف PowerPoint (.pptx) صالحًا.');
  }

  const presXml = await zip.file('ppt/presentation.xml').async('string');
  const $pres = cheerio.load(presXml, { xmlMode: true });
  const sldSz = $pres('p\\:sldSz, sldSz').first();
  const slideW = Number(sldSz.attr('cx') || 12192000) || 12192000;
  const slideH = Number(sldSz.attr('cy') || 6858000) || 6858000;

  const presRelsXml = zip.file('ppt/_rels/presentation.xml.rels')
    ? await zip.file('ppt/_rels/presentation.xml.rels').async('string')
    : '';
  const presRels = new Map<string, string>();
  if (presRelsXml) {
    const $rels = cheerio.load(presRelsXml, { xmlMode: true });
    $rels('Relationship').each((_i, el) => {
      const id = $rels(el).attr('Id');
      const target = $rels(el).attr('Target');
      if (id && target) presRels.set(id, resolveZipTarget('ppt', target));
    });
  }

  const orderedSlidePaths: string[] = [];
  $pres('p\\:sldIdLst p\\:sldId, sldIdLst sldId').each((_i, el) => {
    const rid = $pres(el).attr('r:id') || $pres(el).attr('id');
    const target = rid ? presRels.get(rid) : undefined;
    if (target && zip.file(target)) orderedSlidePaths.push(target);
  });

  if (!orderedSlidePaths.length) {
    Object.keys(zip.files)
      .filter((name) => /^ppt\/slides\/slide\d+\.xml$/i.test(name))
      .sort((a, b) => a.localeCompare(b, undefined, { numeric: true }))
      .forEach((name) => orderedSlidePaths.push(name));
  }

  let defaultBg = '#FFFFFF';
  const themeEntry = Object.keys(zip.files).find((n) => /^ppt\/theme\/theme\d+\.xml$/i.test(n));
  if (themeEntry) {
    const themeXml = await zip.file(themeEntry).async('string');
    const m = themeXml.match(/<a:lt1\b[^>]*>[\s\S]*?<a:(?:srgbClr|sysClr)\b[^>]*?\b(?:lastClr|val)=["']([0-9a-f]{6})["']/i);
    if (m) defaultBg = `#${m[1].toUpperCase()}`;
  }

  const pct = (emu: number, total: number) => Math.max(0, Math.min(100, Number(((emu / total) * 100).toFixed(2))));

  const parsedSlides = [];
  for (const [idx, slidePath] of orderedSlidePaths.slice(0, 40).entries()) {
    const xml = await zip.file(slidePath).async('string');
    const $s = cheerio.load(xml, { xmlMode: true });
    const slideDir = path.posix.dirname(slidePath);
    const relsPath = path.posix.join(slideDir, '_rels', `${path.posix.basename(slidePath)}.rels`);
    const slideRels = new Map<string, string>();
    if (zip.file(relsPath)) {
      const $sr = cheerio.load(await zip.file(relsPath).async('string'), { xmlMode: true });
      $sr('Relationship').each((_i, el) => {
        const id = $sr(el).attr('Id');
        const target = $sr(el).attr('Target');
        if (id && target) slideRels.set(id, resolveZipTarget(slideDir, target));
      });
    }

    let bgHex = defaultBg;
    const bgClr = $s('p\\:bg a\\:srgbClr, bg srgbClr').first().attr('val');
    if (bgClr && /^[0-9a-f]{6}$/i.test(bgClr)) bgHex = `#${bgClr.toUpperCase()}`;

    const texts: Array<{
      x: number;
      y: number;
      w: number;
      h: number;
      paragraphs: Array<{ text: string; dir: 'rtl' | 'ltr'; bold: boolean; fontSize: number; color: string }>;
    }> = [];

    $s('p\\:spTree > p\\:sp, spTree > sp').each((_i, sp) => {
      const $sp = $s(sp);
      const off = $sp.find('p\\:spPr a\\:xfrm a\\:off, spPr xfrm off').first();
      const ext = $sp.find('p\\:spPr a\\:xfrm a\\:ext, spPr xfrm ext').first();
      const x = Number(off.attr('x') || 0);
      const y = Number(off.attr('y') || 0);
      const w = Number(ext.attr('cx') || slideW * 0.8);
      const h = Number(ext.attr('cy') || slideH * 0.15);

      const paragraphs: Array<{ text: string; dir: 'rtl' | 'ltr'; bold: boolean; fontSize: number; color: string }> = [];
      $sp.find('p\\:txBody a\\:p, txBody p').each((_pi, pEl) => {
        const $p = $s(pEl);
        let pText = '';
        let bold = false;
        let fontSize = 14;
        let color = '#19261F';
        $p.find('a\\:r, r').each((_ri, rEl) => {
          const $r = $s(rEl);
          const t = $r.find('a\\:t, t').text();
          pText += t;
          const rPr = $r.find('a\\:rPr, rPr').first();
          if (rPr.attr('b') === '1') bold = true;
          const sz = Number(rPr.attr('sz'));
          if (sz > 0) fontSize = Math.round(sz / 100);
          const clr = rPr.find('a\\:solidFill a\\:srgbClr, solidFill srgbClr').first().attr('val');
          if (clr && /^[0-9a-f]{6}$/i.test(clr)) color = `#${clr.toUpperCase()}`;
        });
        const clean = pText.replace(/\s+/g, ' ').trim();
        if (clean) {
          paragraphs.push({
            text: clean,
            dir: detectTextDir(clean),
            bold,
            fontSize,
            color,
          });
        }
      });

      if (paragraphs.length) {
        texts.push({
          x: pct(x, slideW),
          y: pct(y, slideH),
          w: Math.max(8, pct(w, slideW)),
          h: Math.max(5, pct(h, slideH)),
          paragraphs,
        });
      }
    });

    const images: Array<{ x: number; y: number; w: number; h: number; dataUrl: string }> = [];
    const picNodes = $s('p\\:spTree > p\\:pic, spTree > pic').toArray();
    for (const pic of picNodes.slice(0, 12)) {
      const $pic = $s(pic);
      const blip = $pic.find('a\\:blip, blip').first();
      const rid = blip.attr('r:embed') || blip.attr('embed');
      const mediaPath = rid ? slideRels.get(rid) : undefined;
      if (!mediaPath || !zip.file(mediaPath)) continue;
      const ext = path.extname(mediaPath).toLowerCase();
      const mime = IMAGE_MIME_BY_EXT[ext];
      if (!mime) continue;
      const off = $pic.find('a\\:xfrm a\\:off, xfrm off').first();
      const extEl = $pic.find('a\\:xfrm a\\:ext, xfrm ext').first();
      const mediaBuf: Buffer = await zip.file(mediaPath).async('nodebuffer');
      if (mediaBuf.length > 4 * 1024 * 1024) continue;
      images.push({
        x: pct(Number(off.attr('x') || 0), slideW),
        y: pct(Number(off.attr('y') || 0), slideH),
        w: Math.max(8, pct(Number(extEl.attr('cx') || slideW * 0.3), slideW)),
        h: Math.max(8, pct(Number(extEl.attr('cy') || slideH * 0.3), slideH)),
        dataUrl: `data:${mime};base64,${mediaBuf.toString('base64')}`,
      });
    }

    const tables: Array<{
      x: number;
      y: number;
      w: number;
      h: number;
      rows: Array<Array<{ text: string; dir: 'rtl' | 'ltr' }>>;
    }> = [];
    $s('p\\:graphicFrame, graphicFrame').each((_gi, gf) => {
      const $gf = $s(gf);
      const tbl = $gf.find('a\\:tbl, tbl').first();
      if (!tbl.length) return;
      const off = $gf.find('p\\:xfrm a\\:off, xfrm off').first();
      const extEl = $gf.find('p\\:xfrm a\\:ext, xfrm ext').first();
      const rows: Array<Array<{ text: string; dir: 'rtl' | 'ltr' }>> = [];
      tbl.find('a\\:tr, tr').each((_ri, trEl) => {
        const cells: Array<{ text: string; dir: 'rtl' | 'ltr' }> = [];
        $s(trEl)
          .find('a\\:tc, tc')
          .each((_ci, tcEl) => {
            const cellText = $s(tcEl)
              .find('a\\:t, t')
              .map((_ti, tEl) => $s(tEl).text())
              .get()
              .join(' ')
              .replace(/\s+/g, ' ')
              .trim();
            cells.push({ text: cellText, dir: detectTextDir(cellText) });
          });
        if (cells.length) rows.push(cells);
      });
      if (rows.length) {
        tables.push({
          x: pct(Number(off.attr('x') || slideW * 0.06), slideW),
          y: pct(Number(off.attr('y') || slideH * 0.2), slideH),
          w: Math.max(20, pct(Number(extEl.attr('cx') || slideW * 0.85), slideW)),
          h: Math.max(15, pct(Number(extEl.attr('cy') || slideH * 0.5), slideH)),
          rows,
        });
      }
    });

    const flatParagraphs = texts.flatMap((box) => box.paragraphs.map((p) => p.text));
    parsedSlides.push({
      index: idx + 1,
      background: bgHex,
      title: flatParagraphs[0] || `شريحة ${idx + 1}`,
      bullets: flatParagraphs.slice(1, 6),
      texts,
      images,
      tables,
    });
  }

  return {
    fileName,
    slideWidth: Number((slideW / 914400).toFixed(2)),
    slideHeight: Number((slideH / 914400).toFixed(2)),
    slideCount: parsedSlides.length,
    slides: parsedSlides,
  };
}

export function mountSlideforgeRoutes(app: Express): void {
  // Redirect /slideforge -> /slideforge/ (matching exam_editor pattern)
  app.use('/slideforge', (req: Request, res: Response, next: NextFunction) => {
    const rawPath = req.originalUrl.split('?')[0];
    if (rawPath === '/slideforge') {
      const qsIndex = req.originalUrl.indexOf('?');
      const qs = qsIndex >= 0 ? req.originalUrl.slice(qsIndex) : '';
      res.redirect(302, `/slideforge/${qs}`);
      return;
    }
    next();
  });

  // Static pages & assets for Slideforge (exact original URLs and /slideforge/*)
  app.get(['/slideforge/', '/slideforge/index.html', '/studio', '/studio/'], (_req, res) => {
    serveSlideforgeStatic(res, 'index.html');
  });

  app.get(['/styles.css', '/slideforge/styles.css'], (_req, res) => {
    serveSlideforgeStatic(res, 'styles.css');
  });
  app.get(['/app.js', '/slideforge/app.js'], (_req, res) => {
    serveSlideforgeStatic(res, 'app.js');
  });
  app.get(['/sample-deck.json', '/slideforge/sample-deck.json'], (_req, res) => {
    serveSlideforgeStatic(res, 'sample-deck.json');
  });
  app.get(['/slideforge-logo.svg', '/slideforge/slideforge-logo.svg'], (_req, res) => {
    serveSlideforgeStatic(res, 'slideforge-logo.svg');
  });
  app.get(['/manus-routes.json', '/slideforge/manus-routes.json'], (_req, res) => {
    serveSlideforgeStatic(res, 'manus-routes.json');
  });

  // Slideforge Canva Service App routes (/api/canva/*)
  app.use('/api/canva', async (req: Request, res: Response, next: NextFunction) => {
    let pathname: string;
    try {
      pathname = decodeURIComponent(new URL(req.originalUrl, 'http://localhost').pathname);
    } catch {
      send(res, 400, { ok: false, error: 'رابط غير صالح.' });
      return;
    }
    const handled = await handleCanvaRoute(req, res, pathname, {
      canva,
      readBody,
      send,
      OUT: SLIDEFORGE_OUT,
      safeName,
      validateDeck,
    });
    if (handled === false) {
      next();
    }
  });

  // Slideforge /api/health
  app.get('/api/health', (_req, res) => {
    send(res, 200, { ok: true, service: 'slideforge', time: new Date().toISOString() });
  });

  // Slideforge /api/sample
  app.get('/api/sample', (_req, res) => {
    serveSlideforgeStatic(res, 'sample-deck.json');
  });

  // Slideforge /api/view-pptx (inspect & preview any uploaded PPTX up to 25MB)
  app.post('/api/view-pptx', async (req, res) => {
    try {
      const p = JSON.parse(await readBody(req));
      const rawB64 = String(p.pptxBase64 || '').trim();
      const base64 = rawB64.includes(',') ? rawB64.split(',')[1] : rawB64;
      if (!base64 || base64.length > 36 * 1024 * 1024) {
        throw Error('ملف PowerPoint غير صالح أو يتجاوز الحد المسموح (25MB).');
      }
      const buf = Buffer.from(base64, 'base64');
      const result = await parsePptxForViewer(buf, String(p.fileName || 'presentation.pptx'));
      send(res, 200, { ok: true, ...result });
    } catch (e) {
      const msg = e instanceof Error ? e.message : 'تعذّر قراءة ملف PowerPoint.';
      send(res, 400, { ok: false, error: msg || 'تعذّر قراءة ملف PowerPoint.' });
    }
  });

  // Slideforge /api/theme (reads raw body before express.json)
  app.post('/api/theme', async (req, res) => {
    try {
      const p = JSON.parse(await readBody(req));
      const encoded = String(p.pptxBase64 || '').trim();
      if (!/^[A-Za-z0-9+/]+={0,2}$/.test(encoded) || encoded.length % 4 !== 0 || encoded.length > 21 * 1024 * 1024) {
        throw Error('ملف قالب PowerPoint غير صالح أو كبير جدًا.');
      }
      const theme = await extractTheme(Buffer.from(encoded, 'base64'), p.fileName || 'قالب مخصص');
      send(res, 200, { ok: true, theme });
    } catch (e) {
      const msg = e instanceof Error ? e.message : 'تعذّر قراءة نسق القالب.';
      send(res, 400, { ok: false, error: msg || 'تعذّر قراءة نسق القالب.' });
    }
  });

  // Slideforge /api/convert (reads raw body up to 48MB before express.json)
  app.post('/api/convert', async (req, res) => {
    let pdf: string | undefined;
    try {
      const p = JSON.parse(await readBody(req));
      const source = p.sourceType || 'text';
      const targetSlides = Math.min(20, Math.max(3, Math.round(Number(p.targetSlides) || 8)));
      const template = p.template === 'custom' ? 'custom' : palettes[p.template] ? p.template : 'azure';
      const customTheme = template === 'custom' ? normalizeCustomTheme(p.customTheme) : null;
      if (template === 'custom' && !customTheme) throw Error('أعد رفع قالب PowerPoint قبل استخدامه.');
      let raw = String(p.text || '');
      if (source === 'html') raw = htmlToText(p.html);
      if (source === 'pdf') {
        if (typeof p.pdfBase64 !== 'string' || !/^data:application\/pdf;base64,/.test(p.pdfBase64)) {
          throw Error('ارفع ملف PDF صالحًا أولًا.');
        }
        const buf = Buffer.from(p.pdfBase64.split(',')[1], 'base64');
        if (buf.length > 15 * 1024 * 1024) throw Error('حجم ملف PDF يجب ألا يتجاوز 15MB.');
        pdf = path.join(SLIDEFORGE_OUT, `pdf-${crypto.randomUUID()}.pdf`);
        fs.writeFileSync(pdf, buf);
        raw = await runPdf(pdf);
      }
      if (!raw.trim()) {
        throw Error(
          source === 'pdf'
            ? 'لم نعثر على نص داخل PDF. إذا كان المستند ممسوحًا ضوئيًا فجرّب نسخة قابلة للبحث.'
            : 'لم يتم العثور على محتوى قابل للتحويل.'
        );
      }
      let ai = false;
      let deck: SlideforgeSlide[];
      try {
        deck = await requestAiDeck(raw, source, template, targetSlides);
        ai = true;
      } catch {
        deck = fallbackDeck(raw, source, targetSlides);
      }
      deck = deck.slice(0, 30);
      if (p.autoVisuals !== false) await addVisuals(deck, paletteFor(template, customTheme));
      const images = Array.isArray(p.images) ? p.images.slice(0, 6) : [];
      images.forEach((a: { dataUrl?: string }, i: number) => {
        if (typeof a?.dataUrl === 'string' && /^data:image\/(png|jpeg|jpg|webp);base64,/.test(a.dataUrl)) {
          const s = deck[Math.min(i + 1, deck.length - 1)];
          if (s) s.visual_data = a.dataUrl;
        }
      });
      validateDeck(deck);
      send(res, 200, { ok: true, deck, template, customTheme, targetSlides, ai, source });
    } catch (e) {
      const msg = e instanceof Error ? e.message : 'تعذّر تحويل المحتوى.';
      send(res, 400, { ok: false, error: msg || 'تعذّر تحويل المحتوى.' });
    } finally {
      if (pdf) {
        try {
          fs.unlinkSync(pdf);
        } catch {
          // ignore
        }
      }
    }
  });

  // Slideforge /api/export (reads raw body before express.json)
  app.post('/api/export', async (req, res) => {
    let dir: string | undefined;
    try {
      const p = JSON.parse(await readBody(req));
      const deck = validateDeck(p);
      const id = `${Date.now()}-${crypto.randomBytes(4).toString('hex')}`;
      dir = path.join(SLIDEFORGE_OUT, id);
      fs.mkdirSync(dir, { recursive: true });
      const title = safeName(deck[0].title);
      const pptxPath = path.join(dir, `${title}.pptx`);
      const jsonPath = path.join(dir, `${title}.json`);
      const template = p.template === 'custom' ? 'custom' : palettes[p.template] ? p.template : 'azure';
      const customTheme = template === 'custom' ? normalizeCustomTheme(p.customTheme) : null;
      if (template === 'custom' && !customTheme) throw Error('أعد رفع قالب PowerPoint قبل التصدير.');
      const pptx = await createPptx(deck, template, p.autoVisuals, customTheme);
      await pptx.writeFile({ fileName: pptxPath });
      const jsonSlides = deck.map((s) => {
        const c = { ...s };
        if (c.visual_data) {
          delete c.visual_data;
          c.visual = 'صورة مضمّنة في PowerPoint';
        }
        return c;
      });
      fs.writeFileSync(jsonPath, JSON.stringify({ title: deck[0].title, template, customTheme, slides: jsonSlides }, null, 2), 'utf8');
      setTimeout(() => fs.rmSync(dir as string, { recursive: true, force: true }), 60 * 60 * 1000).unref();
      send(res, 200, {
        ok: true,
        pptx: { url: `/downloads/${id}/${encodeURIComponent(path.basename(pptxPath))}` },
        json: { url: `/downloads/${id}/${encodeURIComponent(path.basename(jsonPath))}` },
      });
    } catch (e) {
      if (dir) {
        try {
          fs.rmSync(dir, { recursive: true, force: true });
        } catch {
          // ignore
        }
      }
      const msg = e instanceof Error ? e.message : 'فشل تصدير العرض.';
      send(res, 400, { ok: false, error: msg || 'فشل تصدير العرض.' });
    }
  });

  // Slideforge /downloads/:id/:filename
  app.get('/downloads/:id/:filename', (req, res) => {
    let pathname: string;
    try {
      pathname = decodeURIComponent(new URL(req.originalUrl, 'http://localhost').pathname);
    } catch {
      send(res, 400, { ok: false, error: 'رابط غير صالح.' });
      return;
    }
    downloadSlideforgeFile(res, pathname);
  });
}
