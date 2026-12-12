/* app.js — رابط کاربری ایجنت اسناد */

var S = {
  orig: null,
  groups: [],
  state: null,
  log: [],
  history: [],
  busy: false,
  warnCount: 0,
  currentFile: null
};

function $(id) { return document.getElementById(id); }

var toastTimer = null;
function toast(msg) {
  var el = $('toast');
  el.textContent = msg;
  el.classList.remove('hidden');
  clearTimeout(toastTimer);
  toastTimer = setTimeout(function () { el.classList.add('hidden'); }, 3200);
}

function setBusy(on) {
  S.busy = on;
  $('sendBtn').disabled = on;
  $('undoBtn').disabled = on || !S.groups.length;
}

function scrollMessages() {
  var box = $('messages');
  box.scrollTop = box.scrollHeight;
}

/* ------------------------------------------------------------ رندر پیام‌ها */

function renderMessages() {
  var box = $('messages');
  box.innerHTML = '';

  if (!S.log.length && S.state) {
    var hint = document.createElement('div');
    hint.className = 'msg agent';
    hint.innerHTML = '<div class="bubble">' + esc(welcomeText()) + '</div>';
    box.appendChild(hint);
  }

  S.log.forEach(function (entry) {
    var wrap = document.createElement('div');
    wrap.className = 'msg ' + (entry.role === 'user' ? 'user' : entry.role === 'note' ? 'note' : 'agent');

    var bubble = document.createElement('div');
    bubble.className = 'bubble';
    bubble.textContent = entry.text;
    wrap.appendChild(bubble);

    if (entry.changes && entry.changes.length) {
      var list = document.createElement('div');
      list.className = 'changes';
      entry.changes.forEach(function (c) {
        var item = document.createElement('div');
        item.className = 'change';
        item.textContent = c;
        list.appendChild(item);
      });
      wrap.appendChild(list);
    }

    box.appendChild(wrap);
  });

  scrollMessages();
}

function welcomeText() {
  var st = S.state;
  if (!st) return '';
  if (st.kind === 'sheet') {
    var count = st.workbook && st.workbook.worksheets ? st.workbook.worksheets.length : 0;
    return 'فایل «' + st.name + '» باز شد: ' + count + ' شیت. چه تغییری بدهم؟';
  }
  if (st.kind === 'doc') {
    return 'سند «' + st.name + '» باز شد: ' + paragraphs(st).length + ' پاراگراف و ' +
      tables(st).length + ' جدول. چه تغییری بدهم؟';
  }
  return 'فایل متنی «' + st.name + '» باز شد (' + (st.text || '').split('\n').length + ' خط). چه تغییری بدهم؟';
}

var SUGGESTIONS = {
  sheet: [
    'یک شیت «خلاصه» بساز که جمع هر ستون عددی را داشته باشد',
    'ستون C را ۱۰٪ زیاد کن',
    'جمع ستون D را در سطر آخر همان ستون بنویس',
    'نام شیت اول را به «گزارش» تغییر بده'
  ],
  doc: [
    'یک بخش «جمع‌بندی» به انتهای سند اضافه کن',
    'پاراگراف اول را کوتاه‌تر بازنویسی کن',
    'یک جدول خالی برای ثبت هزینه‌ها به انتهای سند اضافه کن',
    'همهٔ «۱۴۰۲» را به «۱۴۰۳» تغییر بده'
  ],
  text: [
    'از این متن یک جدول بساز و فایل اکسل بده',
    'این متن را به فایل ورد با تیتر و بخش‌بندی تبدیل کن',
    'یک بخش جمع‌بندی به انتهای متن اضافه کن'
  ]
};

function renderSuggestions() {
  var box = $('suggestions');
  box.innerHTML = '';
  if (!S.state || S.busy) return;
  (SUGGESTIONS[S.state.kind] || []).forEach(function (text) {
    var btn = document.createElement('button');
    btn.type = 'button';
    btn.className = 'chip';
    btn.textContent = text;
    btn.addEventListener('click', function () { send(text); });
    box.appendChild(btn);
  });
}

/* ----------------------------------------------------------- کارت فایل */

function renderFileCard() {
  var st = S.state;
  if (!st) return;
  $('fileName').textContent = st.name;
  $('fileBadge').textContent = st.kind === 'sheet' ? (S.orig && S.orig.csv ? 'csv' : 'xlsx')
    : st.kind === 'doc' ? 'docx' : 'txt';

  var bits = [kindLabel(st.kind)];
  if (st.kind === 'sheet' && st.workbook) {
    var ws = sheetByName(st.workbook, st.activeSheet) || st.workbook.worksheets[0];
    bits.push(st.workbook.worksheets.length + ' شیت');
    if (ws) bits.push((ws.rowCount || 0) + ' سطر');
  } else if (st.kind === 'doc') {
    bits.push(paragraphs(st).length + ' پاراگراف');
    bits.push(tables(st).length + ' جدول');
  } else {
    bits.push((st.text || '').split('\n').length + ' خط');
  }
  bits.push(S.groups.length + ' تغییر اعمال‌شده');
  $('fileMeta').textContent = bits.join(' · ');
  $('fileLabel').textContent = st.name + ' · ' + kindLabel(st.kind);
  $('undoBtn').disabled = !S.groups.length || S.busy;
}

/* ------------------------------------------------------------- پیش‌نمایش */

function renderPreview() {
  if (!S.state) return;
  $('preview').innerHTML = previewHtml(S.state);
}

function renderOutputs() {
  var box = $('outputs');
  var files = (S.state && S.state.generated) || [];
  box.innerHTML = '';
  var pill = $('outCount');
  if (files.length) {
    pill.textContent = files.length;
    pill.classList.remove('hidden');
  } else {
    pill.classList.add('hidden');
  }

  if (!files.length) {
    box.innerHTML = '<p class="empty">هنوز فایل تازه‌ای ساخته نشده. مثلاً بگو «از این متن یک فایل اکسل بساز».</p>';
    return;
  }

  files.forEach(function (f) {
    var card = document.createElement('div');
    card.className = 'out-card';

    var info = document.createElement('div');
    var name = document.createElement('div');
    name.className = 'name';
    name.textContent = f.name;
    var meta = document.createElement('div');
    meta.className = 'meta';
    meta.textContent = (f.mime.indexOf('sheet') !== -1 ? 'اکسل' : f.mime.indexOf('word') !== -1 ? 'ورد' : 'متن') +
      ' · ' + fmtBytes(f.size);
    info.appendChild(name);
    info.appendChild(meta);

    var btn = document.createElement('button');
    btn.className = 'ghost-btn';
    btn.type = 'button';
    btn.textContent = 'دریافت';
    btn.addEventListener('click', function () { shareOrDownload(f.blob, f.name); });

    card.appendChild(info);
    card.appendChild(btn);
    box.appendChild(card);
  });
}

/* ---------------------------------------------------------------- فایل */

function resetWorkspace() {
  S.orig = null;
  S.groups = [];
  S.state = null;
  S.log = [];
  S.history = [];
  S.warnCount = 0;
  S.currentFile = null;
  $('workspace').classList.add('hidden');
  $('dropZone').classList.remove('hidden');
  $('fileLabel').textContent = 'فایلی انتخاب نشده';
  $('fileInput').value = '';
}

async function openFile(file) {
  if (!file) return;
  if (typeof ExcelJS === 'undefined' || typeof JSZip === 'undefined') {
    toast('کتابخانه‌ها لود نشدند؛ اتصال اینترنت را بررسی کن و صفحه را دوباره باز کن');
    return;
  }
  if (file.size > 25 * 1024 * 1024) {
    toast('فایل بزرگ‌تر از ۲۵ مگابایت است');
    return;
  }
  setBusy(true);
  toast('در حال خواندن فایل…');
  try {
    S.orig = await loadSource(file);
    S.groups = [];
    S.log = [];
    S.history = [];
    S.warnCount = 0;
    await refresh();
    $('dropZone').classList.add('hidden');
    $('workspace').classList.remove('hidden');
    switchTab('chat');
    renderMessages();
  } catch (e) {
    resetWorkspace();
    toast('خواندن فایل ممکن نشد: ' + (e && e.message ? e.message : e));
  } finally {
    setBusy(false);
    renderSuggestions();
  }
}

async function refresh() {
  if (!S.orig) return;
  S.state = await buildState(S.orig, S.groups);
  S.currentFile = await mainFile(S.state, S.orig);
  renderFileCard();
  renderPreview();
  renderOutputs();
  renderSuggestions();
}

/* ---------------------------------------------------------------- چت */

function pushEntry(role, text, changes) {
  S.log.push({ role: role, text: text, changes: changes || [] });
  renderMessages();
}

function addThinking() {
  var box = $('messages');
  var wrap = document.createElement('div');
  wrap.className = 'msg agent thinking';
  wrap.innerHTML = '<div class="bubble"><span class="dots"><span></span><span></span><span></span></span></div>';
  box.appendChild(wrap);
  scrollMessages();
  return wrap;
}

async function send(text) {
  var message = String(text || '').trim();
  if (!message || S.busy) return;
  if (!S.orig) { toast('اول یک فایل انتخاب کن'); return; }

  var settings = loadSettings();
  if (!settings.apiKey && !isLocalBase(settings.baseUrl)) {
    openSettings();
    toast('کلید API را در تنظیمات بگذار');
    return;
  }

  $('chatInput').value = '';
  autoGrow();
  pushEntry('user', message);
  S.history.push({ role: 'user', content: message });

  setBusy(true);
  renderSuggestions();
  var thinking = addThinking();

  var before = { changes: (S.state && S.state.changes.length) || 0, warnings: S.warnCount };

  try {
    var raw = await callModel({
      system: buildSystemPrompt(S.state, S.orig),
      messages: S.history.slice(-10),
      settings: settings
    });
    var result = parseAgentJson(raw);

    var reply = result.reply || '';
    if (result.question) reply = (reply ? reply + '\n' : '') + result.question;
    if (!reply) reply = 'انجام شد.';

    var changes = [];
    if (result.ops.length) {
      S.groups.push(result.ops);
      try {
        await refresh();
      } catch (e) {
        S.groups.pop();
        await refresh();
        throw e;
      }
      changes = S.state.changes.slice(before.changes);
    }

    if (thinking.parentNode) thinking.parentNode.removeChild(thinking);
    pushEntry('agent', reply, changes);

    var newWarnings = S.state.warnings.slice(before.warnings);
    S.warnCount = S.state.warnings.length;
    if (newWarnings.length) {
      pushEntry('note', 'این موارد اعمال نشد:\n' + newWarnings.join('\n'));
    }

    var summary = changes.length ? ' [اعمال شد: ' + changes.join('؛ ') + ']' : '';
    var warnNote = newWarnings.length ? ' [اعمال نشد: ' + newWarnings.join('؛ ') + ']' : '';
    S.history.push({ role: 'assistant', content: reply + summary + warnNote });
  } catch (e) {
    if (thinking.parentNode) thinking.parentNode.removeChild(thinking);
    pushEntry('note', 'خطا: ' + (e && e.message ? e.message : e));
    S.history.push({ role: 'assistant', content: 'خطا رخ داد.' });
  } finally {
    setBusy(false);
    renderSuggestions();
    autoGrow();
  }
}

/* ------------------------------------------------------------- دانلود */

async function shareOrDownload(blob, name) {
  var file = new File([blob], name, { type: blob.type || 'application/octet-stream' });
  if (navigator.canShare && navigator.canShare({ files: [file] })) {
    try {
      await navigator.share({ files: [file], title: name });
      return;
    } catch (e) {
      if (e && e.name === 'AbortError') return;
    }
  }
  var url = URL.createObjectURL(blob);
  var a = document.createElement('a');
  a.href = url;
  a.download = name;
  a.rel = 'noopener';
  document.body.appendChild(a);
  a.click();
  a.remove();
  setTimeout(function () { URL.revokeObjectURL(url); }, 5000);
}

/* --------------------------------------------------------------- تب‌ها */

function switchTab(name) {
  document.querySelectorAll('.tab').forEach(function (tab) {
    tab.classList.toggle('active', tab.dataset.tab === name);
  });
  $('panelChat').classList.toggle('hidden', name !== 'chat');
  $('panelPreview').classList.toggle('hidden', name !== 'preview');
  $('panelOutputs').classList.toggle('hidden', name !== 'outputs');
  if (name === 'chat') scrollMessages();
}

/* ------------------------------------------------------------ تنظیمات */

function openSettings() {
  var s = loadSettings();
  $('setBaseUrl').value = s.baseUrl;
  $('setApiKey').value = s.apiKey;
  $('setModel').value = s.model;
  $('settingsModal').classList.remove('hidden');
}

function closeSettings() {
  $('settingsModal').classList.add('hidden');
}

/* ------------------------------------------------------------- ورودی */

function autoGrow() {
  var el = $('chatInput');
  el.style.height = 'auto';
  el.style.height = Math.min(el.scrollHeight, 120) + 'px';
}

document.addEventListener('DOMContentLoaded', function () {
  $('fileInput').addEventListener('change', function (e) {
    var file = e.target.files && e.target.files[0];
    if (file) openFile(file);
  });

  var drop = $('dropZone');
  ['dragenter', 'dragover'].forEach(function (evt) {
    drop.addEventListener(evt, function (e) { e.preventDefault(); });
  });
  drop.addEventListener('drop', function (e) {
    e.preventDefault();
    var file = e.dataTransfer && e.dataTransfer.files && e.dataTransfer.files[0];
    if (file) openFile(file);
  });

  $('chatForm').addEventListener('submit', function (e) {
    e.preventDefault();
    send($('chatInput').value);
  });

  $('chatInput').addEventListener('input', autoGrow);
  $('chatInput').addEventListener('keydown', function (e) {
    if (e.key === 'Enter' && !e.shiftKey) {
      e.preventDefault();
      send($('chatInput').value);
    }
  });

  $('downloadBtn').addEventListener('click', function () {
    if (!S.currentFile) return;
    shareOrDownload(S.currentFile.blob, S.currentFile.name);
  });

  $('undoBtn').addEventListener('click', async function () {
    if (S.busy || !S.groups.length) return;
    setBusy(true);
    try {
      S.groups.pop();
      if (S.history.length) S.history.pop();
      if (S.log.length) S.log.pop();
      await refresh();
      S.warnCount = (S.state && S.state.warnings.length) || 0;
      renderMessages();
      toast('آخرین تغییر برگشت');
    } catch (e) {
      toast('واگرد ممکن نشد: ' + (e && e.message ? e.message : e));
    } finally {
      setBusy(false);
    }
  });

  $('resetBtn').addEventListener('click', function () {
    if (S.busy) return;
    resetWorkspace();
  });

  $('settingsBtn').addEventListener('click', openSettings);
  $('closeSettings').addEventListener('click', closeSettings);
  $('saveSettings').addEventListener('click', function () {
    saveSettings({
      baseUrl: $('setBaseUrl').value.trim() || DEFAULT_SETTINGS.baseUrl,
      apiKey: $('setApiKey').value.trim(),
      model: $('setModel').value.trim() || DEFAULT_SETTINGS.model
    });
    closeSettings();
    toast('تنظیمات ذخیره شد');
  });

  document.querySelectorAll('.tab').forEach(function (tab) {
    tab.addEventListener('click', function () { switchTab(tab.dataset.tab); });
  });

  renderMessages();
});
