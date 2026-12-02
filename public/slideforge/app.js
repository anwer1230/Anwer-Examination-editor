const state = {
  deck: [],
  current: 0,
  template: 'azure',
  customTheme: null,
  customTemplateFileName: '',
  assets: [],
  pdfData: '',
  pdfFileName: '',
  activeSource: 'text'
};

const $ = selector => document.querySelector(selector);
const $$ = selector => [...document.querySelectorAll(selector)];
const defaultThemes = {
  azure: { name: 'أفق', bg: 'F0F5FB', ink: '183451', accent: '2F80ED', soft: 'D7E7F8', headFont: 'Cairo', bodyFont: 'IBM Plex Sans Arabic', latinFont: 'Inter' },
  midnight: { name: 'ليل', bg: '17243A', ink: 'F5F4EC', accent: '67B9A7', soft: '2E4051', headFont: 'Changa', bodyFont: 'Cairo', latinFont: 'Montserrat' },
  coral: { name: 'مرجان', bg: 'FFF3EE', ink: '503328', accent: 'E9825F', soft: 'F6D7CA', headFont: 'Tajawal', bodyFont: 'Amiri', latinFont: 'Lora' },
  minimal: { name: 'مساحة', bg: 'F5F5F1', ink: '29342D', accent: '668170', soft: 'E4E9E1', headFont: 'IBM Plex Sans Arabic', bodyFont: 'Tajawal', latinFont: 'DM Sans' },
  forest: { name: 'غابة', bg: 'EFF5EC', ink: '20382D', accent: '43815F', soft: 'D8E8D7', headFont: 'Tajawal', bodyFont: 'IBM Plex Sans Arabic', latinFont: 'DM Sans' },
  lavender: { name: 'بنفسج', bg: 'F3F0FA', ink: '342B4F', accent: '8064B5', soft: 'E3DCF1', headFont: 'Cairo', bodyFont: 'Tajawal', latinFont: 'Montserrat' },
  sunrise: { name: 'شروق', bg: 'FFF5E8', ink: '4B3223', accent: 'D97935', soft: 'F5DEC6', headFont: 'Changa', bodyFont: 'IBM Plex Sans Arabic', latinFont: 'Lora' },
  ocean: { name: 'محيط', bg: 'EAF5F6', ink: '173B45', accent: '168697', soft: 'CFE7E8', headFont: 'Amiri', bodyFont: 'Cairo', latinFont: 'Inter' }
};

function esc(value) {
  return String(value ?? '').replace(/[&<>"']/g, char => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[char]));
}
function direction(value) { return /[\u0600-\u06ff]/.test(String(value || '')) ? 'rtl' : 'ltr'; }
function activeTheme() { return state.template === 'custom' ? (state.customTheme || defaultThemes.azure) : (defaultThemes[state.template] || defaultThemes.azure); }
function fontFor(value, role = 'body') {
  const theme = activeTheme();
  return direction(value) === 'rtl' ? (role === 'head' ? theme.headFont : theme.bodyFont) : theme.latinFont;
}
function safeFontCss(value) { return `"${String(value || 'Arial').replace(/["'<>\\]/g, '')}", sans-serif`; }
function templateName(key = state.template) { return key === 'custom' ? (state.customTheme?.name || 'قالب مخصص') : (defaultThemes[key]?.name || 'أفق'); }
function toast(message, error = false) {
  const el = $('#toast');
  el.textContent = message;
  el.style.background = error ? '#a33b35' : '';
  el.classList.add('show');
  clearTimeout(toast.timer);
  toast.timer = setTimeout(() => el.classList.remove('show'), 3600);
}
function fileData(file) {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = () => resolve(reader.result);
    reader.onerror = reject;
    reader.readAsDataURL(file);
  });
}
function openUploadDB() {
  return new Promise((resolve, reject) => {
    if (!window.indexedDB) return reject(new Error('التخزين المحلي غير متاح في هذا المتصفح.'));
    const request = indexedDB.open('slideforge-upload-cache', 1);
    request.onupgradeneeded = () => request.result.createObjectStore('uploads');
    request.onsuccess = () => resolve(request.result);
    request.onerror = () => reject(request.error || new Error('تعذّر فتح التخزين المحلي.'));
  });
}
async function storeUpload(key, file) {
  const db = await openUploadDB();
  return new Promise((resolve, reject) => {
    const tx = db.transaction('uploads', 'readwrite');
    tx.objectStore('uploads').put({ blob: file, name: file.name, type: file.type, size: file.size }, key);
    tx.oncomplete = () => { db.close(); resolve(); };
    tx.onerror = () => { db.close(); reject(tx.error || new Error('تعذّر حفظ الملف محليًا.')); };
    tx.onabort = () => { db.close(); reject(tx.error || new Error('أُلغي حفظ الملف.')); };
  });
}
async function readStoredUpload(key) {
  const db = await openUploadDB();
  return new Promise((resolve, reject) => {
    const tx = db.transaction('uploads', 'readonly');
    const request = tx.objectStore('uploads').get(key);
    request.onsuccess = () => resolve(request.result || null);
    request.onerror = () => reject(request.error || new Error('تعذّرت استعادة الملف.'));
    tx.oncomplete = () => db.close();
    tx.onerror = () => { db.close(); reject(tx.error || new Error('تعذّرت استعادة الملف.')); };
  });
}
async function deleteStoredUpload(key) {
  const db = await openUploadDB();
  return new Promise((resolve, reject) => {
    const tx = db.transaction('uploads', 'readwrite');
    tx.objectStore('uploads').delete(key);
    tx.oncomplete = () => { db.close(); resolve(); };
    tx.onerror = () => { db.close(); reject(tx.error || new Error('تعذّر حذف الملف المحلي.')); };
  });
}
async function imageData(file) {
  const raw = await fileData(file);
  if (file.type !== 'image/webp') return raw;
  const bitmap = await createImageBitmap(file);
  const canvas = document.createElement('canvas');
  canvas.width = bitmap.width;
  canvas.height = bitmap.height;
  canvas.getContext('2d').drawImage(bitmap, 0, 0);
  return canvas.toDataURL('image/png');
}
function htmlText(html) {
  const doc = new DOMParser().parseFromString(html, 'text/html');
  doc.querySelectorAll('script,style,template,noscript,svg').forEach(node => node.remove());
  for (const node of doc.querySelectorAll('h1,h2,h3,h4,h5,h6,p,li,tr,blockquote')) node.insertAdjacentText('afterend', '\n');
  return (doc.body.textContent || '').replace(/\u00a0/g, ' ').replace(/[ \t]+/g, ' ').replace(/\n\s*\n\s*\n/g, '\n\n').trim();
}
function splitFallbackUnits(text) {
  return String(text || '').replace(/\f/g, '\n').split(/\n+|(?<=[.!?؟])\s+|(?<=[،,؛;])\s+/).map(x => x.replace(/^[-*•\d.)]+\s*/, '').trim()).filter(Boolean);
}
function makeFallback(text, sourceType, targetSlides = 8) {
  const blocks = String(text || '').replace(/\f/g, '\n\n').split(/\n\s*\n/).map(x => x.trim()).filter(Boolean);
  const firstLine = (blocks[0] || '').split('\n')[0].trim();
  const title = firstLine && firstLine.length < 95 ? firstLine : (sourceType === 'pdf' ? 'عرض من ملف PDF' : 'عرض جديد');
  const remaining = firstLine && firstLine.length < 95 ? blocks.slice(1) : blocks;
  const body = remaining.join('\n').trim();
  const slides = [{ type: 'cover', title, subtitle: 'عرض تقديمي من إعداد شرائح' }];
  if (!body) return slides;

  let units = splitFallbackUnits(body);
  const requestedBodySlides = Math.max(1, Math.min(19, Number(targetSlides) - 1 || 1));
  if (units.length < requestedBodySlides) {
    const words = body.split(/\s+/).filter(Boolean);
    if (words.length >= requestedBodySlides) {
      units = [];
      const perChunk = Math.ceil(words.length / requestedBodySlides);
      for (let i = 0; i < words.length; i += perChunk) units.push(words.slice(i, i + perChunk).join(' '));
    }
  }
  const count = Math.min(requestedBodySlides, units.length);
  for (let i = 0; i < count; i++) {
    const start = Math.floor(i * units.length / count);
    const end = Math.floor((i + 1) * units.length / count);
    const bullets = units.slice(start, end).slice(0, 5);
    slides.push({ title: `المحور ${i + 1}`, subtitle: '', bullets: bullets.length ? bullets : [units[start]] });
  }
  return slides.slice(0, Math.min(20, targetSlides));
}

function renderTemplatePicker() {
  const button = $('#custom-template-card');
  if (state.customTheme) {
    const theme = state.customTheme;
    button.hidden = false;
    button.style.setProperty('--preview-bg', `#${theme.bg}`);
    button.style.setProperty('--preview-accent', `#${theme.accent}`);
    button.style.setProperty('--preview-soft', `#${theme.soft}`);
    button.innerHTML = `<span class="theme-preview"><i></i><b></b><em></em></span><strong>${esc(theme.name)}</strong><small>${esc(theme.headFont)} · ${esc(theme.latinFont)}</small><span class="selected-mark">✓</span>`;
    const colors = [theme.bg, theme.ink, theme.accent, theme.soft].map(color => `<i style="background:#${esc(color)}"></i>`).join('');
    $('#custom-theme-summary').innerHTML = `<strong>${esc(theme.name)}</strong> · العناوين: ${esc(theme.headFont)} · النص: ${esc(theme.bodyFont)} · اللاتينية: ${esc(theme.latinFont)} <span class="theme-swatches">${colors}</span>`;
    $('#custom-theme-summary').hidden = false;
    $('#remove-template').hidden = false;
    $('#template-file-name').textContent = state.customTemplateFileName ? `القالب المحمّل: ${state.customTemplateFileName}` : '';
  } else {
    button.hidden = true;
    $('#custom-theme-summary').hidden = true;
    $('#remove-template').hidden = true;
    $('#template-file-name').textContent = '';
  }
  $$('.template-card').forEach(card => card.classList.toggle('selected', card.dataset.template === state.template));
}
function setTemplate(key) {
  if (key === 'custom' && !state.customTheme) return;
  state.template = defaultThemes[key] || key === 'custom' ? key : 'azure';
  try { localStorage.setItem('slideforge-template-choice', state.template); } catch {}
  renderTemplatePicker();
  $('#template-badge').textContent = `قالب ${templateName()}`;
  renderCanvas();
}

function layoutSlide(slide, index) {
  const theme = activeTheme();
  const isCover = slide.type === 'cover' || index === 0;
  const bullets = slide.bullets || [];
  let visual = slide.visual_data ? `<div class="preview-visual"><img src="${esc(slide.visual_data)}" alt="" /></div>` : '';
  if (!visual && $('#auto-visuals').checked && !isCover) {
    const icons = ['✳', '◈', '↗', '◉', '✣', '▦'];
    visual = `<div class="preview-visual" style="background:#${theme.soft};color:#${theme.accent}"><span class="visual-symbol">${icons[(index - 1) % icons.length]}</span></div>`;
  }
  const titleAlign = direction(slide.title) === 'rtl' ? 'right' : 'left';
  const subtitleAlign = direction(slide.subtitle) === 'rtl' ? 'right' : 'left';
  return `<div class="slide-preview ${isCover ? 'cover' : ''}" style="background:#${theme.bg};color:#${theme.ink};--accent:#${theme.accent};font-family:${esc(safeFontCss(theme.bodyFont))}"><span class="preview-band" style="background:#${theme.accent}"></span><span class="preview-accent" style="background:#${theme.accent}"></span><h2 dir="${direction(slide.title)}" style="font-family:${esc(safeFontCss(fontFor(slide.title, 'head')))};text-align:${titleAlign}">${esc(slide.title || `شريحة ${index + 1}`)}</h2><p dir="${direction(slide.subtitle)}" style="font-family:${esc(safeFontCss(fontFor(slide.subtitle)))};text-align:${subtitleAlign}">${esc(slide.subtitle || '')}</p>${!isCover ? `<div class="preview-content">${bullets.slice(0, 5).map(item => `<div class="preview-bullet" dir="${direction(item)}" style="font-family:${esc(safeFontCss(fontFor(item)))};text-align:${direction(item) === 'rtl' ? 'right' : 'left'}">${esc(item)}</div>`).join('')}${slide.code ? `<pre dir="ltr">${esc(slide.code)}</pre>` : ''}</div>${visual}<span class="preview-number">${String(index + 1).padStart(2, '0')}</span>` : ''}</div>`;
}
function renderList() {
  const theme = activeTheme();
  $('#slides-list').innerHTML = state.deck.map((slide, index) => `<button type="button" class="slide-list-item ${index === state.current ? 'active' : ''}" data-slide="${index}"><span class="thumb ${slide.type === 'cover' ? 'cover' : ''}" style="${slide.type === 'cover' ? '' : `background:#${theme.bg};color:#${theme.ink}`} "><span class="thumb-title">${esc(slide.title || 'شريحة')}</span><span class="thumb-subtitle">${esc(slide.subtitle || '')}</span><span class="thumb-art" style="background:#${theme.accent}"></span></span><span class="slide-list-meta"><strong>${esc(slide.title || `شريحة ${index + 1}`)}</strong><span>${String(index + 1).padStart(2, '0')}</span></span></button>`).join('');
  $('#slide-count').textContent = `${state.deck.length} شرائح`;
}
function renderInspector() {
  const slide = state.deck[state.current];
  if (!slide) return;
  $('#inspector-form').innerHTML = `<label>عنوان الشريحة<input data-field="title" value="${esc(slide.title || '')}" /></label><label>وصف قصير<input data-field="subtitle" value="${esc(slide.subtitle || '')}" /></label>${slide.type === 'cover' ? '' : `<label>النقاط — كل نقطة في سطر<textarea data-field="bullets">${esc((slide.bullets || []).join('\n'))}</textarea></label>`}`;
}
function renderCanvas() {
  const slide = state.deck[state.current];
  const canvas = $('#slide-canvas');
  if (!slide) {
    canvas.className = 'slide-canvas empty-canvas';
    canvas.innerHTML = '<span class="empty-star">✳</span><strong>ستظهر الشرائح هنا</strong><small>اختر المحتوى أعلاه للبدء</small>';
    $('#canvas-title').textContent = 'ابدأ بإنشاء عرضك';
    $('#canvas-index').textContent = '0 / 0';
    $('#inspector-badge').textContent = '—';
    $('#inspector-form').innerHTML = '<div class="inspector-empty">أنشئ عرضًا لتعديل عناوينه ونقاطه.</div>';
    $('#delete-slide').disabled = true;
    return;
  }
  canvas.className = 'slide-canvas';
  canvas.innerHTML = layoutSlide(slide, state.current);
  $('#canvas-title').textContent = slide.title || 'شريحة';
  $('#canvas-index').textContent = `${state.current + 1} / ${state.deck.length}`;
  $('#inspector-badge').textContent = String(state.current + 1).padStart(2, '0');
  $('#delete-slide').disabled = state.deck.length < 2;
  renderInspector();
  renderList();
}
function renderAll() { renderList(); renderCanvas(); }
function assignUserImages() {
  if (!state.assets.length || !state.deck.length) return;
  state.assets.forEach((asset, index) => {
    const slide = state.deck[Math.min(index + 1, state.deck.length - 1)];
    if (slide) slide.visual_data = asset.dataUrl;
  });
}

async function convert() {
  const button = $('#create-deck');
  const source = state.activeSource;
  const targetSlides = Number($('#slide-target').value || 8);
  const payload = {
    sourceType: source,
    template: state.template,
    targetSlides,
    customTheme: state.template === 'custom' ? state.customTheme : undefined,
    autoVisuals: $('#auto-visuals').checked,
    images: state.assets
  };
  if (source === 'text') payload.text = $('#source-text').value.trim();
  if (source === 'html') payload.html = $('#source-html').value.trim();
  if (source === 'pdf') payload.pdfBase64 = state.pdfData;
  if (source === 'text' && !payload.text) return toast('أضف نصًا لنحوّله إلى عرض.', true);
  if (source === 'html' && !payload.html) return toast('أضف كود HTML أولًا.', true);
  if (source === 'pdf' && !payload.pdfBase64) return toast('اختر ملف PDF أولًا.', true);

  button.disabled = true;
  button.innerHTML = '<span class="create-stars">✳</span> نرتّب أفكارك…';
  try {
    const response = await fetch('/api/convert', { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify(payload) });
    const data = await response.json();
    if (!response.ok || !data.ok) throw new Error(data.error || 'تعذّر إنشاء العرض.');
    state.deck = data.deck;
    state.template = data.template || state.template;
    if (data.customTheme) state.customTheme = data.customTheme;
    assignUserImages();
    state.current = 0;
    renderTemplatePicker();
    renderAll();
    $('#workspace').scrollIntoView({ behavior: 'smooth', block: 'start' });
    const countNote = state.deck.length === targetSlides ? `اكتمل عرضك في ${state.deck.length} شرائح.` : `أُنشئت ${state.deck.length} من ${targetSlides} شرائح؛ لم نكرر محتوى غير كافٍ.`;
    toast(data.ai ? `${countNote} نظم الذكاء الاصطناعي المحتوى.` : `${countNote} راجع العرض وعدّله قبل التنزيل.`);
  } catch (error) {
    const raw = source === 'text' ? payload.text : source === 'html' ? htmlText(payload.html) : '';
    if (source !== 'pdf' && raw) {
      state.deck = makeFallback(raw, source, targetSlides);
      assignUserImages();
      state.current = 0;
      renderAll();
      $('#workspace').scrollIntoView({ behavior: 'smooth', block: 'start' });
      toast(`أُنشئت مسودة من ${state.deck.length} شرائح دون الترتيب الذكي.`);
    } else {
      toast(error.message || 'تعذّر استخراج محتوى PDF.', true);
    }
  } finally {
    button.disabled = false;
    button.innerHTML = '<span class="create-stars">✳</span> أنشئ عرضي <span class="arrow">←</span>';
  }
}

function validateDeck() {
  if (!state.deck.length) throw Error('أنشئ عرضًا قبل التصدير.');
  if (state.deck.length > 30) throw Error('الحد الأقصى 30 شريحة.');
  state.deck.forEach((slide, index) => {
    if (!slide || typeof slide.title !== 'string') throw Error(`عنوان الشريحة ${index + 1} غير صالح.`);
    if (slide.bullets && !Array.isArray(slide.bullets)) throw Error('قائمة النقاط غير صالحة.');
  });
}
async function exportDeck() {
  const button = $('#export-top');
  button.disabled = true;
  try {
    validateDeck();
    const response = await fetch('/api/export', {
      method: 'POST', headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ slides: state.deck, template: state.template, customTheme: state.template === 'custom' ? state.customTheme : undefined, assets: state.assets, autoVisuals: $('#auto-visuals').checked })
    });
    const data = await response.json();
    if (!response.ok || !data.ok) throw Error(data.error || 'تعذّر تصدير العرض.');
    $('#download-links').innerHTML = `<a class="download-link" href="${esc(data.pptx.url)}"><span>تنزيل PowerPoint</span><span>ملف PPTX ←</span></a><a class="download-link" href="${esc(data.json.url)}"><span>تنزيل هيكل الشرائح</span><span>ملف JSON ←</span></a>`;
    $('#download-modal').hidden = false;
    toast('تم إنشاء ملف PowerPoint قابل للتحرير.');
  } catch (error) {
    toast(error.message || 'فشل تصدير العرض.', true);
  } finally {
    button.disabled = false;
  }
}
async function importTemplate(file, restoring = false) {
  if (!file) return;
  if (!/\.(pptx|potx)$/i.test(file.name)) {
    toast('اختر قالب PowerPoint بصيغة PPTX أو POTX.', true);
    $('#template-input').value = '';
    return;
  }
  if (file.size > 15 * 1024 * 1024) {
    toast('حجم القالب يجب ألا يتجاوز 15 ميغابايت.', true);
    $('#template-input').value = '';
    return;
  }
  const button = $('#template-input');
  if (!restoring) button.disabled = true;
  let fileCached = restoring;
  try {
    if (!restoring) { try { await storeUpload('template', file); fileCached = true; } catch {} }
    const dataUrl = await fileData(file);
    const base64 = String(dataUrl).split(',')[1];
    const response = await fetch('/api/theme', { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ fileName: file.name, pptxBase64: base64 }) });
    const data = await response.json();
    if (!response.ok || !data.ok) throw new Error(data.error || 'تعذّر قراءة نسق القالب.');
    state.customTheme = data.theme;
    state.customTemplateFileName = file.name;
    let themeCached = false;
    try { localStorage.setItem('slideforge-custom-theme', JSON.stringify({ theme: data.theme, fileName: file.name })); themeCached = true; } catch {}
    if (themeCached) { try { await deleteStoredUpload('template'); fileCached = false; } catch {} }
    renderTemplatePicker();
    setTemplate('custom');
    const persistenceNote = themeCached ? '' : fileCached ? ' احتُفظ بملف القالب لاستعادته عند إعادة الفتح.' : ' سيبقى النسق لهذه الجلسة فقط لأن التخزين المحلي غير متاح.';
    toast(`تمت معاينة نسق «${data.theme.name}» وتطبيقه على شرائح العرض.${persistenceNote}`);
  } catch (error) {
    try { await deleteStoredUpload('template'); } catch {}
    toast(error.message || 'تعذّر فتح قالب PowerPoint.', true);
  } finally {
    if (!restoring) { button.disabled = false; button.value = ''; }
  }
}
async function removeCustomTemplate() {
  state.customTheme = null;
  state.customTemplateFileName = '';
  try { localStorage.removeItem('slideforge-custom-theme'); } catch {}
  try { await deleteStoredUpload('template'); } catch {}
  $('#template-input').value = '';
  if (state.template === 'custom') state.template = 'azure';
  renderTemplatePicker();
  setTemplate(state.template);
  toast('تمت إزالة القالب المخصص.');
}
function loadDemo() {
  state.deck = [
    { type: 'cover', title: 'مستقبل المدن الخضراء', subtitle: 'رؤية عملية لحياة حضرية أفضل' },
    { title: 'لماذا المدن الخضراء الآن؟', subtitle: 'فرصة للتغيير تبدأ اليوم', bullets: ['يعيش أكثر من نصف سكان العالم في المدن.', 'تُسهم المباني والنقل في جانب كبير من الانبعاثات.', 'التصميم الذكي يجعل النمو أكثر صحة واستدامة.'] },
    { title: 'ثلاثة محاور للتغيير', subtitle: 'من الرؤية إلى أثر ملموس', bullets: ['طاقة نظيفة: مبانٍ تستهلك أقل وتنتج أكثر.', 'تنقّل ذكي: نقل عام ومسارات آمنة للدراجات.', 'مساحات حيوية: حدائق قريبة ومجتمع مترابط.'] },
    { title: 'نقيس الأثر', subtitle: 'مؤشرات تساعدنا على التقدم', bullets: ['خفض استهلاك الطاقة وانبعاثات الكربون.', 'زيادة المساحات الخضراء المتاحة للسكان.', 'تحسين الوصول إلى وسائل النقل المستدامة.'] }
  ];
  state.current = 0;
  setTemplate('coral');
  renderAll();
  $('#workspace').scrollIntoView({ behavior: 'smooth' });
  toast('تم تحميل نموذج عرضك.');
}
function activateSource(source) {
  state.activeSource = source;
  $$('.source-tab').forEach(tab => tab.classList.toggle('active', tab.dataset.source === source));
  $$('.source-panel').forEach(panel => panel.classList.toggle('active', panel.dataset.panel === source));
}
async function restoreUploadedState() {
  try {
    const saved = JSON.parse(localStorage.getItem('slideforge-custom-theme') || 'null');
    const theme = saved?.theme;
    const validColors = ['bg', 'ink', 'accent', 'soft'].every(key => /^[0-9a-f]{6}$/i.test(theme?.[key] || ''));
    if (validColors && ['name', 'headFont', 'bodyFont', 'latinFont'].every(key => typeof theme[key] === 'string')) {
      state.customTheme = theme;
      state.customTemplateFileName = String(saved.fileName || 'قالب مخصص').slice(0, 160);
    }
  } catch {}
  let choice = 'azure';
  try { choice = localStorage.getItem('slideforge-template-choice') || 'azure'; } catch {}
  state.template = choice === 'custom' && state.customTheme ? 'custom' : (defaultThemes[choice] ? choice : 'azure');
  renderTemplatePicker();
  $('#template-badge').textContent = `قالب ${templateName()}`;
  renderCanvas();
  try {
    const pdfExpected = localStorage.getItem('slideforge-pdf-present') === '1';
    const pdf = await readStoredUpload('pdf');
    if (pdf?.blob) {
      state.pdfData = await fileData(pdf.blob);
      state.pdfFileName = pdf.name || 'ملف PDF';
      $('#pdf-file-name').textContent = `${state.pdfFileName} · ${(Number(pdf.size || pdf.blob.size) / 1024 / 1024).toFixed(1)} MB`;
      $('#clear-pdf').hidden = false;
      activateSource('pdf');
    } else if (pdfExpected) {
      localStorage.removeItem('slideforge-pdf-present');
      toast('لم نستطع استعادة ملف PDF المحفوظ. اختره من جديد.', true);
    }
  } catch {
    try { if (localStorage.getItem('slideforge-pdf-present') === '1') toast('تعذرت استعادة ملف PDF من التخزين المحلي. اختره من جديد.', true); } catch {}
  }
  try {
    const pending = await readStoredUpload('template');
    if (pending?.blob) await importTemplate(new File([pending.blob], pending.name || 'قالب.pptx', { type: pending.type || 'application/vnd.openxmlformats-officedocument.presentationml.presentation' }), true);
  } catch { toast('تعذرت استعادة القالب المحلي. أعد اختيار ملف PPTX أو POTX.', true); }
}

$$('.source-tab').forEach(button => button.addEventListener('click', () => {
  activateSource(button.dataset.source);
}));
$('#template-options').addEventListener('click', event => {
  const button = event.target.closest('[data-template]');
  if (button) setTemplate(button.dataset.template);
});
$('#template-input').addEventListener('change', event => importTemplate(event.target.files?.[0]));
$('#choose-canva-template').addEventListener('click', () => $('#template-input').click());
$('#remove-template').addEventListener('click', removeCustomTemplate);
$('#create-deck').addEventListener('click', convert);
$('#export-top').addEventListener('click', exportDeck);
$('#export-workspace').addEventListener('click', exportDeck);
$('#load-demo').addEventListener('click', loadDemo);
$('#add-slide').addEventListener('click', () => {
  state.deck.push({ title: 'شريحة جديدة', subtitle: '', bullets: ['أضف فكرتك هنا'] });
  state.current = state.deck.length - 1;
  renderAll();
});
$('#delete-slide').addEventListener('click', () => {
  if (state.deck.length < 2) return;
  state.deck.splice(state.current, 1);
  state.current = Math.max(0, state.current - 1);
  renderAll();
});
$('#prev-slide').addEventListener('click', () => {
  if (state.deck.length) { state.current = Math.max(0, state.current - 1); renderAll(); }
});
$('#next-slide').addEventListener('click', () => {
  if (state.deck.length) { state.current = Math.min(state.deck.length - 1, state.current + 1); renderAll(); }
});
$('#slides-list').addEventListener('click', event => {
  const button = event.target.closest('[data-slide]');
  if (button) { state.current = Number(button.dataset.slide); renderAll(); }
});
$('#inspector-form').addEventListener('input', event => {
  const field = event.target.dataset.field;
  const slide = state.deck[state.current];
  if (!field || !slide) return;
  if (field === 'bullets') slide.bullets = event.target.value.split('\n').filter(item => item.trim());
  else slide[field] = event.target.value;
  renderCanvas();
  renderList();
});
$('#pdf-input').addEventListener('change', async event => {
  const file = event.target.files?.[0];
  if (!file) return;
  if (file.size > 15 * 1024 * 1024) {
    toast('حجم PDF يجب ألا يتجاوز 15 ميغابايت.', true);
    event.target.value = '';
    return;
  }
  try {
    let fileCached = false;
    try {
      await storeUpload('pdf', file);
      fileCached = true;
      try { localStorage.setItem('slideforge-pdf-present', '1'); } catch {}
    } catch {}
    state.pdfData = await fileData(file);
    state.pdfFileName = file.name;
    $('#pdf-file-name').textContent = `${file.name} · ${(file.size / 1024 / 1024).toFixed(1)} MB`;
    $('#clear-pdf').hidden = false;
    activateSource('pdf');
    toast(fileCached ? 'تم حفظ ملف PDF محليًا وسيبقى ظاهرًا إذا أُعيد فتح الصفحة.' : 'تم تحميل PDF لهذه الجلسة، لكن التخزين المحلي غير متاح لضمان استعادته بعد إعادة فتح الصفحة.');
  } catch {
    toast('تعذّر قراءة ملف PDF. حاول اختيار الملف مجددًا.', true);
  }
});
$('#clear-pdf').addEventListener('click', async () => {
  state.pdfData = '';
  state.pdfFileName = '';
  $('#pdf-input').value = '';
  $('#pdf-file-name').textContent = 'PDF حتى 15 ميغابايت';
  $('#clear-pdf').hidden = true;
  try { localStorage.removeItem('slideforge-pdf-present'); } catch {}
  try { await deleteStoredUpload('pdf'); } catch {}
  toast('تمت إزالة ملف PDF.');
});
$('#image-input').addEventListener('change', async event => {
  const files = [...(event.target.files || [])].slice(0, 6);
  state.assets = [];
  for (const file of files) {
    if (!file.type.startsWith('image/')) continue;
    if (file.size > 2 * 1024 * 1024) { toast(`الصورة ${file.name} أكبر من 2 ميغابايت.`, true); continue; }
    state.assets.push({ name: file.name, dataUrl: await imageData(file) });
  }
  const box = $('#selected-images');
  box.hidden = !state.assets.length;
  box.innerHTML = state.assets.map((asset, index) => `<span class="asset-chip"><img src="${asset.dataUrl}" alt="" />${esc(asset.name)}<button data-remove="${index}" aria-label="إزالة الصورة">×</button></span>`).join('');
});
$('#selected-images').addEventListener('click', event => {
  const button = event.target.closest('[data-remove]');
  if (!button) return;
  state.assets.splice(Number(button.dataset.remove), 1);
  $('#image-input').value = '';
  button.closest('.asset-chip')?.remove();
  $('#selected-images').hidden = !state.assets.length;
});
$('#close-download').addEventListener('click', () => { $('#download-modal').hidden = true; });
$('#download-modal').addEventListener('click', event => { if (event.target.id === 'download-modal') event.currentTarget.hidden = true; });
$('#source-text').addEventListener('input', event => { $('#text-count').textContent = `${event.target.value.trim() ? event.target.value.trim().split(/\s+/).length : 0} كلمة`; });
$('#auto-visuals').addEventListener('change', renderCanvas);
document.addEventListener('keydown', event => { if (event.key === 'Escape') $('#download-modal').hidden = true; });
renderTemplatePicker();
restoreUploadedState();

let canvaSelected = null;
let canvaDataset = {};
let canvaContinuation = '';
async function loadCanvaTemplates(reset = true) {
  const status = $('#canva-status');
  const gallery = $('#canva-gallery');
  if (reset) { canvaContinuation = ''; gallery.innerHTML = ''; }
  status.textContent = 'جارٍ جلب قوالب فريق Canva…';
  const params = new URLSearchParams();
  const query = $('#canva-search').value.trim();
  if (query) params.set('query', query);
  if (!reset && canvaContinuation) params.set('continuation', canvaContinuation);
  try {
    const response = await fetch(`/api/canva/templates?${params}`);
    const result = await response.json();
    if (!response.ok || !result.ok) throw Error(result.error || 'تعذّر تحميل القوالب.');
    canvaContinuation = result.continuation || '';
    status.textContent = `${result.items.length} قالب متاح لفريقك.`;
    if (!result.items.length && reset) gallery.innerHTML = '<p class="canva-empty">لم نعثر على قوالب مطابقة.</p>';
    result.items.forEach(item => {
      const card = document.createElement('button');
      card.type = 'button'; card.className = 'canva-template-card';
      card.innerHTML = `${item.thumbnail.url ? `<img src="${esc(item.thumbnail.url)}" alt="" loading="lazy">` : '<span class="canva-thumb-placeholder">Canva</span>'}<strong>${esc(item.title)}</strong><small>اختيار القالب</small>`;
      card.addEventListener('click', () => selectCanvaTemplate(item));
      gallery.append(card);
    });
    gallery.querySelector('.canva-more')?.remove();
    if (canvaContinuation) { const more=document.createElement('button');more.type='button';more.className='canva-more';more.textContent='تحميل المزيد';more.addEventListener('click',()=>loadCanvaTemplates(false));gallery.append(more); }
  } catch (error) {
    status.textContent = error.message;
    if (reset) gallery.innerHTML = '<p class="canva-empty">لم يتصل التطبيق بمكتبة Canva. تحقّق من إعداد Service App على الخادم.</p>';
  }
}
async function selectCanvaTemplate(item) {
  $('#canva-status').textContent = `جارٍ قراءة حقول «${item.title}»…`;
  try {
    const response = await fetch(`/api/canva/templates/${encodeURIComponent(item.id)}/dataset`);
    const result = await response.json();
    if (!response.ok || !result.ok) throw Error(result.error || 'تعذّر قراءة حقول القالب.');
    canvaSelected = item; canvaDataset = result.dataset || {};
    $('#canva-selected').hidden = false;
    $('#canva-selected').innerHTML = `<strong>القالب المحدد: ${esc(item.title)}</strong>${item.thumbnail.url ? `<img src="${esc(item.thumbnail.url)}" alt="معاينة القالب">` : ''}<span>${Object.values(canvaDataset).filter(x=>x?.type==='text').length} حقل نصي قابل للتعبئة</span>`;
    $('#canva-status').textContent = 'تم اختيار القالب. أنشئ عرضًا ثم طبّق القالب عليه.';
    $('#export-canva').hidden = false;
    toast('تم تحديد قالب Canva.');
  } catch (error) { toast(error.message, true); }
}
function openCanvaMapping() {
  if (!canvaSelected) return toast('اختر قالبًا من مكتبة Canva أولًا.', true);
  if (!state.deck.length) return toast('أنشئ عرضًا أولًا ثم طبّق عليه قالب Canva.', true);
  const fields = Object.entries(canvaDataset).filter(([,meta])=>meta?.type==='text');
  if (!fields.length) return toast('هذا القالب لا يحتوي حقولًا نصية معلّمة.', true);
  $('#canva-field-controls').innerHTML = fields.map(([key],i) => {
    const normalized=key.toLowerCase();
    const numbered=normalized.match(/(?:slide|page|شريحة)[ _-]*(\d+)/i);
    const slideIndex=numbered?Math.max(0,Math.min(state.deck.length-1,Number(numbered[1])-1)):Math.min(i,state.deck.length-1);
    const slide=state.deck[slideIndex];
    const titleField=/(title|heading|headline|عنوان|رأس)/i.test(key);
    const subtitleField=/(subtitle|subheading|description|وصف)/i.test(key);
    let initial;
    if(titleField) initial=slide.title||'';
    else if(subtitleField) initial=slide.subtitle||'';
    else if(fields.length===1) initial=state.deck.map((item,n)=>[`[${n+1}] ${item.title}`,item.subtitle,...(item.bullets||[])].filter(Boolean).join('\n')).join('\n\n');
    else initial=[slide.title,slide.subtitle,...(slide.bullets||[])].filter(Boolean).join('\n');
    return `<label>${esc(key)}<textarea data-canva-key="${esc(key)}">${esc(initial)}</textarea></label>`;
  }).join('');
  $('#canva-result').innerHTML=''; $('#canva-create').disabled=false; $('#canva-create').textContent='إنشاء وتصدير PPTX';
  $('#canva-map-modal').hidden=false;
}
async function createCanvaPresentation() {
  const button=$('#canva-create');button.disabled=true;button.textContent='جارٍ إنشاء نسخة في Canva…';
  try {
    const data={};
    $$('#canva-field-controls textarea').forEach(el=>data[el.dataset.canvaKey]={type:'text',text:el.value});
    const response=await fetch('/api/canva/export',{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify({templateId:canvaSelected.id,title:state.deck[0]?.title,deck:{slides:state.deck},data})});
    const result=await response.json();if(!response.ok||!result.ok)throw Error(result.error||'تعذّر إنشاء عرض Canva.');
    $('#canva-result').innerHTML=`<a class="download-link" href="${esc(result.pptx.url)}"><span>تنزيل PowerPoint من Canva</span><span>PPTX ←</span></a>${result.designUrl?`<a class="download-link" href="${esc(result.designUrl)}" target="_blank" rel="noopener noreferrer"><span>فتح التصميم في Canva</span><span>معاينة ↗</span></a>`:''}${result.thumbnailUrl?`<img class="canva-result-preview" src="${esc(result.thumbnailUrl)}" alt="معاينة التصميم الناتج">`:''}`;
    button.textContent='تم إنشاء PPTX';toast('أنشأت Canva التصميم وحافظت على القالب الأصلي.');
  } catch(error){toast(error.message||'فشل تصدير Canva.',true);button.disabled=false;button.textContent='إعادة المحاولة';}
}
$('#canva-refresh').addEventListener('click',()=>loadCanvaTemplates(true));
$('#canva-search-button').addEventListener('click',()=>loadCanvaTemplates(true));
$('#canva-search').addEventListener('keydown',event=>{if(event.key==='Enter')loadCanvaTemplates(true)});
$('#export-canva').addEventListener('click',openCanvaMapping);
$('#canva-create').addEventListener('click',createCanvaPresentation);
$('#close-canva-map').addEventListener('click',()=>$('#canva-map-modal').hidden=true);
$('#canva-map-modal').addEventListener('click',event=>{if(event.target.id==='canva-map-modal')event.currentTarget.hidden=true});
fetch('/api/canva/status').then(r=>r.json()).then(status=>{if(status.configured)loadCanvaTemplates();else $('#canva-status').textContent='بانتظار إعداد بيانات Canva Service App الآمنة على الخادم.'}).catch(()=>$('#canva-status').textContent='تعذّر التحقق من اتصال Canva.');
