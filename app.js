/* ═══════════ Учет электроэнергии ПО-36 ═══════════ */
'use strict';

const DOCX_MIME = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document';

const KEYS = {
  settings: 'po36_settings',
  history: 'po36_history',
  last: 'po36_last',
};

const DEFAULT_SETTINGS = {
  email: '',
  subject: 'Показания счетчиков ПО-36 {DATE}',
  body: 'Направляю показания счетчиков ПО-36 от {DATE}.',
  factor: 20,
  factorBoth: false,
  customTemplate: null,      // dataURL своего template.docx
  customTemplateName: '',
};

/* ── Состояние ── */
let settings = load(KEYS.settings, { ...DEFAULT_SETTINGS });
let history = load(KEYS.history, []);
let last = load(KEYS.last, { day: null, night: null });

/* ── Хранилище ── */
function load(key, fallback) {
  try {
    const raw = localStorage.getItem(key);
    return raw ? JSON.parse(raw) : structuredClone(fallback);
  } catch { return structuredClone(fallback); }
}
function save(key, value) {
  try { localStorage.setItem(key, JSON.stringify(value)); } catch (e) { toast('Не удалось сохранить: ' + e.message, true); }
}

/* ── Утилиты ── */
const $ = (id) => document.getElementById(id);

function parseNum(str) {
  if (str == null) return NaN;
  const s = String(str).trim().replace(/\s/g, '').replace(',', '.');
  if (s === '') return NaN;
  return Number(s);
}

function fmt(n) {
  if (!isFinite(n)) return '—';
  const r = Math.round(n * 1000) / 1000;
  return String(r).replace('.', ',');
}

function todayISO() {
  const d = new Date();
  return d.getFullYear() + '-' +
    String(d.getMonth() + 1).padStart(2, '0') + '-' +
    String(d.getDate()).padStart(2, '0');
}

function isoToRu(iso) {
  const [y, m, d] = iso.split('-');
  return `${d}.${m}.${y}`;
}

let toastTimer = null;
function toast(msg, isError = false) {
  const el = $('toast');
  el.textContent = msg;
  el.className = 'toast' + (isError ? ' error' : '');
  clearTimeout(toastTimer);
  toastTimer = setTimeout(() => el.classList.add('hidden'), 3500);
}

/* ── Табы ── */
const TITLES = { met: 'Показания', history: 'История', settings: 'Настройки' };

document.querySelectorAll('.tab').forEach(tab => {
  tab.addEventListener('click', () => {
    document.querySelectorAll('.tab').forEach(t => t.classList.toggle('active', t === tab));
    document.querySelectorAll('.screen').forEach(s => s.classList.remove('active'));
    $('screen-' + tab.dataset.tab).classList.add('active');
    $('screenTitle').textContent = TITLES[tab.dataset.tab];
    if (tab.dataset.tab === 'history') renderHistory();
    window.scrollTo(0, 0);
  });
});

/* ═══════════ Предыдущие показания ═══════════ */
function renderPrevView() {
  $('prevDayView').textContent = last.day != null ? fmt(last.day) : '—';
  $('prevNightView').textContent = last.night != null ? fmt(last.night) : '—';
}

$('btnPrevEdit').addEventListener('click', () => {
  $('prevDayInput').value = last.day != null ? String(last.day).replace('.', ',') : '';
  $('prevNightInput').value = last.night != null ? String(last.night).replace('.', ',') : '';
  $('prevView').classList.add('hidden');
  $('prevEdit').classList.remove('hidden');
  $('btnPrevEdit').classList.add('hidden');
  $('prevDayInput').focus();
});

$('btnPrevCancel').addEventListener('click', () => {
  $('prevView').classList.remove('hidden');
  $('prevEdit').classList.add('hidden');
  $('btnPrevEdit').classList.remove('hidden');
});

$('btnPrevSave').addEventListener('click', () => {
  const day = $('prevDayInput').value.trim() === '' ? null : parseNum($('prevDayInput').value);
  const night = $('prevNightInput').value.trim() === '' ? null : parseNum($('prevNightInput').value);
  if (day != null && !isFinite(day)) return toast('Некорректное значение «День»', true);
  if (night != null && !isFinite(night)) return toast('Некорректное значение «Ночь»', true);
  last = { day, night };
  save(KEYS.last, last);
  renderPrevView();
  $('prevView').classList.remove('hidden');
  $('prevEdit').classList.add('hidden');
  $('btnPrevEdit').classList.remove('hidden');
  recalc();
  toast('Предыдущие показания сохранены');
});

/* ═══════════ Расчет в реальном времени ═══════════ */
function calcDiff(curr, prev, factor, applyFactor) {
  const base = (curr || 0) - (prev || 0);
  return applyFactor ? base * factor : base;
}

function recalc() {
  const currDay = parseNum($('inpDay').value);
  const currNight = parseNum($('inpNight').value);
  const factor = settings.factor;
  const both = settings.factorBoth;

  $('coefDayHint').textContent = '×' + fmt(factor);
  $('coefNightHint').textContent = both ? '×' + fmt(factor) : 'без коэф.';

  const hasCurr = isFinite(currDay) || isFinite(currNight);
  const diffDay = hasCurr ? calcDiff(isFinite(currDay) ? currDay : 0, last.day, factor, true) : null;
  const diffNight = hasCurr ? calcDiff(isFinite(currNight) ? currNight : 0, last.night, factor, both) : null;
  const total = (diffDay != null ? diffDay : 0) + (diffNight != null ? diffNight : 0);

  $('calcDiffDay').textContent = diffDay != null ? fmt(diffDay) : '—';
  $('calcDiffNight').textContent = diffNight != null ? fmt(diffNight) : '—';
  $('calcTotal').textContent = diffDay != null || diffNight != null ? fmt(total) : '—';

  const warnLess = (isFinite(currDay) && last.day != null && currDay < last.day) ||
                   (isFinite(currNight) && last.night != null && currNight < last.night);
  $('calcWarning').classList.toggle('hidden', !warnLess);
  $('prevMissingHint').classList.toggle('hidden', last.day != null || last.night != null);
}

['inpDay', 'inpNight'].forEach(id => $(id).addEventListener('input', recalc));

/* ═══════════ Генерация .docx ═══════════ */
async function getTemplateBuffer() {
  if (settings.customTemplate) {
    const base64 = settings.customTemplate.split(',').pop();
    const bin = atob(base64);
    const bytes = new Uint8Array(bin.length);
    for (let i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i);
    return bytes.buffer;
  }
  const resp = await fetch('./template.docx');
  if (!resp.ok) throw new Error('template.docx не найден (' + resp.status + ')');
  return await resp.arrayBuffer();
}

async function buildDocx(data) {
  if (typeof docxtemplater === 'undefined' || typeof PizZip === 'undefined') {
    throw new Error('Библиотеки не загружены. Нужен доступ в интернет при первом запуске.');
  }
  const buf = await getTemplateBuffer();
  const zip = new PizZip(new Uint8Array(buf));
  const doc = new docxtemplater(zip, {
    paragraphLoop: true,
    linebreaks: true,
    nullGetter: () => '',
  });
  doc.render(data);
  return doc.getZip().generate({
    type: 'blob',
    outputType: 'blob',
    mimeType: DOCX_MIME,
  });
}

function docDataFrom(record) {
  return {
    DATE: isoToRu(record.dateISO),
    PREV_DAY: fmt(record.prevDay),
    PREV_NIGHT: fmt(record.prevNight),
    CURR_DAY: fmt(record.currDay),
    CURR_NIGHT: fmt(record.currNight),
    DIFF_DAY: fmt(record.diffDay),
    DIFF_NIGHT: fmt(record.diffNight),
  };
}

function fileNameFor(record) {
  return `Показания_ПО-36_${isoToRu(record.dateISO)}.docx`;
}

/* Собирает record из формы (или null при ошибке) */
function recordFromForm() {
  const dateISO = $('inpDate').value || todayISO();
  const currDay = parseNum($('inpDay').value);
  const currNight = parseNum($('inpNight').value);
  if (!isFinite(currDay) && !isFinite(currNight)) {
    toast('Введите показания (День и/или Ночь)', true);
    return null;
  }
  const cd = isFinite(currDay) ? currDay : 0;
  const cn = isFinite(currNight) ? currNight : 0;
  const factor = settings.factor;
  return {
    id: Date.now() + '-' + Math.random().toString(36).slice(2, 8),
    dateISO,
    prevDay: last.day != null ? last.day : 0,
    prevNight: last.night != null ? last.night : 0,
    currDay: cd,
    currNight: cn,
    diffDay: calcDiff(cd, last.day, factor, true),
    diffNight: calcDiff(cn, last.night, factor, settings.factorBoth),
    factor,
    factorBoth: settings.factorBoth,
    createdAt: new Date().toISOString(),
  };
}

/* ═══════════ Отправка / скачивание ═══════════ */
async function shareRecord(record) {
  let blob;
  try { blob = await buildDocx(docDataFrom(record)); }
  catch (e) { return toast('Ошибка документа: ' + e.message, true); }

  const file = new File([blob], fileNameFor(record), { type: DOCX_MIME });
  const dateRu = isoToRu(record.dateISO);
  const subject = (settings.subject || '').replaceAll('{DATE}', dateRu);
  const text = (settings.body || '').replaceAll('{DATE}', dateRu);

  // iOS: штатный share sheet с вложением
  if (navigator.canShare && navigator.canShare({ files: [file] })) {
    try {
      await navigator.share({ files: [file], title: subject, text });
      return true; // пользователь отправил или выбрал приложение
    } catch (e) {
      if (e.name === 'AbortError') return null; // пользователь отменил
      // падаем на резервный вариант
    }
  }

  // Резерв: скачать файл + mailto с готовой темой/текстом
  saveAs(blob, file.name);
  if (settings.email) {
    const href = `mailto:${encodeURIComponent(settings.email)}?subject=${encodeURIComponent(subject)}&body=${encodeURIComponent(text)}`;
    setTimeout(() => { window.location.href = href; }, 400);
  }
  toast('Файл скачан. Приложите его к письму' + (settings.email ? ' — черновик письма открыт.' : '.'));
  return true;
}

async function downloadRecord(record) {
  try {
    const blob = await buildDocx(docDataFrom(record));
    saveAs(blob, fileNameFor(record));
    toast('Файл скачан: ' + fileNameFor(record));
  } catch (e) { toast('Ошибка: ' + e.message, true); }
}

/* «Сформировать и отправить» */
$('btnShare').addEventListener('click', async () => {
  const record = recordFromForm();
  if (!record) return;
  const result = await shareRecord(record);
  if (result === null) return; // отмена share — ничего не сохраняем
  history.unshift(record);
  save(KEYS.history, history);
  last = { day: record.currDay, night: record.currNight };
  save(KEYS.last, last);
  renderPrevView();
  recalc();
  toast('Показания сохранены в историю');
});

/* «Просто скачать .docx» */
$('btnDownload').addEventListener('click', () => {
  const record = recordFromForm();
  if (record) downloadRecord(record);
});

/* ═══════════ История ═══════════ */
function renderHistory() {
  const list = $('historyList');
  list.innerHTML = '';
  $('historyEmpty').classList.toggle('hidden', history.length > 0);

  history.forEach(rec => {
    const item = document.createElement('div');
    item.className = 'hist-item';

    const head = document.createElement('div');
    head.className = 'hist-head';
    head.innerHTML = `
      <div>
        <div class="hist-date">${isoToRu(rec.dateISO)}</div>
        <div class="hist-summary">День ${fmt(rec.currDay)} · Ночь ${fmt(rec.currNight)}</div>
      </div>
      <div class="hist-total">${fmt(rec.diffDay + rec.diffNight)}</div>`;

    const actions = document.createElement('div');
    actions.className = 'hist-actions';

    const btnDl = document.createElement('button');
    btnDl.className = 'btn btn-secondary';
    btnDl.type = 'button';
    btnDl.textContent = 'Скачать';
    btnDl.addEventListener('click', () => downloadRecord(rec));

    const btnSend = document.createElement('button');
    btnSend.className = 'btn btn-secondary';
    btnSend.type = 'button';
    btnSend.textContent = 'Отправить';
    btnSend.addEventListener('click', () => shareRecord(rec));

    const btnDel = document.createElement('button');
    btnDel.className = 'btn btn-danger';
    btnDel.type = 'button';
    btnDel.textContent = 'Удалить';
    btnDel.addEventListener('click', () => {
      if (!confirm(`Удалить запись от ${isoToRu(rec.dateISO)}?`)) return;
      history = history.filter(h => h.id !== rec.id);
      save(KEYS.history, history);
      renderHistory();
      toast('Запись удалена');
    });

    actions.append(btnDl, btnSend, btnDel);
    head.addEventListener('click', () => item.classList.toggle('open'));
    item.append(head, actions);
    list.appendChild(item);
  });
}

/* ═══════════ Настройки ═══════════ */
function applySettingsToForm() {
  $('setEmail').value = settings.email || '';
  $('setSubject').value = settings.subject || '';
  $('setBody').value = settings.body || '';
  $('setFactor').value = String(settings.factor).replace('.', ',');
  $('setFactorBoth').checked = !!settings.factorBoth;
  renderTplStatus();
}

function saveSettingsFromForm() {
  settings.email = $('setEmail').value.trim();
  settings.subject = $('setSubject').value.trim() || DEFAULT_SETTINGS.subject;
  settings.body = $('setBody').value.trim() || DEFAULT_SETTINGS.body;
  const f = parseNum($('setFactor').value);
  settings.factor = isFinite(f) && f > 0 ? f : DEFAULT_SETTINGS.factor;
  settings.factorBoth = $('setFactorBoth').checked;
  save(KEYS.settings, settings);
  recalc();
}

['setEmail', 'setSubject', 'setBody', 'setFactor'].forEach(id =>
  $(id).addEventListener('input', saveSettingsFromForm));
$('setFactorBoth').addEventListener('change', saveSettingsFromForm);

/* ── Свой шаблон .docx ── */
function renderTplStatus() {
  const has = !!settings.customTemplate;
  $('tplStatus').textContent = has
    ? 'Используется свой шаблон: ' + (settings.customTemplateName || 'custom.docx')
    : 'Используется стандартный template.docx';
  $('btnTplReset').classList.toggle('hidden', !has);
}

$('btnTplUpload').addEventListener('click', () => $('inpTemplate').click());
$('inpTemplate').addEventListener('change', (e) => {
  const file = e.target.files[0];
  if (!file) return;
  const reader = new FileReader();
  reader.onload = () => {
    settings.customTemplate = reader.result; // dataURL
    settings.customTemplateName = file.name;
    save(KEYS.settings, settings);
    renderTplStatus();
    toast('Свой шаблон загружен');
  };
  reader.onerror = () => toast('Не удалось прочитать файл', true);
  reader.readAsDataURL(file);
  e.target.value = '';
});

$('btnTplReset').addEventListener('click', () => {
  settings.customTemplate = null;
  settings.customTemplateName = '';
  save(KEYS.settings, settings);
  renderTplStatus();
  toast('Возвращен стандартный шаблон');
});

/* ── Экспорт / импорт базы ── */
$('btnExport').addEventListener('click', () => {
  const data = JSON.stringify({
    version: 1,
    exportedAt: new Date().toISOString(),
    settings, history, last,
  }, null, 2);
  const blob = new Blob([data], { type: 'application/json' });
  const d = todayISO();
  saveAs(blob, `ПО-36_баз_${d}.json`);
  toast('База экспортирована');
});

$('btnImport').addEventListener('click', () => $('inpImport').click());
$('inpImport').addEventListener('change', (e) => {
  const file = e.target.files[0];
  if (!file) return;
  const reader = new FileReader();
  reader.onload = () => {
    try {
      const data = JSON.parse(reader.result);
      if (!Array.isArray(data.history)) throw new Error('нет списка истории');
      if (!confirm('Импортировать? Текущие данные будут заменены.')) return;
      settings = { ...DEFAULT_SETTINGS, ...(data.settings || {}) };
      history = data.history;
      last = data.last || { day: null, night: null };
      save(KEYS.settings, settings);
      save(KEYS.history, history);
      save(KEYS.last, last);
      applySettingsToForm();
      renderPrevView();
      recalc();
      toast('База импортирована');
    } catch (err) {
      toast('Файл поврежден: ' + err.message, true);
    }
  };
  reader.readAsText(file);
  e.target.value = '';
});

/* ═══════════ Инициализация ═══════════ */
$('inpDate').value = todayISO();
applySettingsToForm();
renderPrevView();
recalc();

/* Service Worker: только по https или localhost */
if ('serviceWorker' in navigator &&
    (location.protocol === 'https:' || ['localhost', '127.0.0.1'].includes(location.hostname))) {
  window.addEventListener('load', () => {
    navigator.serviceWorker.register('./service-worker.js')
      .catch(err => console.warn('SW не зарегистрирован:', err));
  });
}