/* llm.js — تماس با مدل و ساخت پرامپت عامل */

var SETTINGS_KEY = 'docagent.settings.v1';

var DEFAULT_SETTINGS = {
  baseUrl: 'https://api.openai.com/v1',
  apiKey: '',
  model: 'gpt-4o-mini'
};

function loadSettings() {
  var saved = {};
  try { saved = JSON.parse(localStorage.getItem(SETTINGS_KEY) || '{}') || {}; } catch (e) { saved = {}; }
  return {
    baseUrl: normalizeBase(saved.baseUrl || DEFAULT_SETTINGS.baseUrl),
    apiKey: saved.apiKey || '',
    model: saved.model || DEFAULT_SETTINGS.model
  };
}

function normalizeBase(url) {
  var base = String(url === undefined || url === null ? '' : url).trim();
  if (!base) base = DEFAULT_SETTINGS.baseUrl;
  if (!/^https?:\/\//i.test(base)) base = 'http://' + base;
  base = base.replace(/\/+$/, '');
  if (/^https?:\/\/[^/]+:11434$/i.test(base)) base += '/v1';
  return base;
}

function saveSettings(patch) {
  var next = Object.assign(loadSettings(), patch || {});
  try { localStorage.setItem(SETTINGS_KEY, JSON.stringify(next)); } catch (e) { /* حالت خصوصی */ }
  return next;
}

function isLocalBase(base) {
  return /^https?:\/\/(localhost|127\.0\.0\.1|0\.0\.0\.0|\[::1\])(:|\/|$)/.test(String(base || ''));
}

var OPS_SPEC = [
  '## عملیات مجاز (فقط از این‌ها استفاده کن)',
  '',
  'برای اکسل:',
  '{"op":"set_cell","sheet":"نام شیت","cell":"B2","value":1500}',
  '{"op":"set_cell","sheet":"نام شیت","cell":"D2","formula":"SUM(B2:C2)"}',
  '{"op":"set_range","sheet":"نام شیت","start":"A2","values":[["الف",10],["ب",20]]}',
  '{"op":"set_column_values","sheet":"نام شیت","column":"C","start_row":2,"values":[120,340,560]}',
  '{"op":"append_rows","sheet":"نام شیت","rows":[["ج",30]]}',
  '{"op":"add_sheet","name":"نام شیت نو","headers":["ستون۱","ستون۲"],"rows":[["الف",10]]}',
  '{"op":"rename_sheet","sheet":"نام فعلی","name":"نام جدید"}',
  '{"op":"delete_sheet","sheet":"نام شیت"}',
  '{"op":"delete_rows","sheet":"نام شیت","start_row":5,"count":2}',
  '',
  'برای ورد:',
  '{"op":"replace_paragraph","index":3,"text":"متن کامل پاراگراف جدید"}',
  '{"op":"delete_paragraph","index":3}',
  '{"op":"insert_paragraph","after_index":3,"text":"پاراگراف جدید","style":"normal|heading1|heading2|bullet"}',
  '{"op":"append_paragraph","text":"پاراگراف در انتهای سند","style":"normal"}',
  '{"op":"replace_text","find":"متن قدیمی","replace":"متن جدید"}',
  '{"op":"insert_table","after_index":3,"headers":["نام","مبلغ"],"rows":[["الف",100]]}',
  '{"op":"set_table_cell","table":0,"row":1,"col":2,"text":"مقدار جدید"}',
  '',
  'برای فایل متنی (txt، md):',
  '{"op":"replace_text","find":"...","replace":"..."}',
  '{"op":"append_text","text":"..."}',
  '{"op":"set_text","text":"کل متن جدید"}',
  '',
  'برای ساختن فایل تازه (فایل اصلی دست‌نخورده می‌ماند):',
  '{"op":"new_xlsx","filename":"جدول.xlsx","sheets":[{"name":"Sheet1","headers":["ستون۱","ستون۲"],"rows":[["الف",10]]}]}',
  '{"op":"new_docx","filename":"سند.docx","blocks":[{"type":"h1","text":"عنوان"},{"type":"p","text":"پاراگراف"},' +
    '{"type":"bullet","text":"مورد"},{"type":"table","headers":["نام"],"rows":[["الف"]]}]}',
  '{"op":"new_text","filename":"متن.txt","text":"..."}'
].join('\n');

function buildSystemPrompt(state, orig) {
  var head = 'تو «ایجنت اسناد» هستی: دستیاری که فایل‌های کاری یک سازمان را می‌خواند و ویرایش می‌کند و فارسی جواب می‌دهد.\n' +
    'فایل باز: ' + state.name + ' — نوع: ' + kindLabel(state.kind) + '\n\n';

  var rules = [
    '',
    '## قواعد',
    '- خروجی تو فقط یک JSON است؛ هیچ متنی بیرون از JSON ننویس و از ``` استفاده نکن.',
    '- شکل خروجی: {"reply":"متن کوتاه فارسی","ops":[...],"question":"اختیاری"}',
    '- reply: حداکثر ۳ خط، فارسی، فقط بگو چه تغییری دادی. اگر فقط سؤال بود، ops را خالی بگذار.',
    '- کمترین تغییر لازم را بده. هیچ‌وقت کل فایل را از نو نساز.',
    '- شمارهٔ پاراگراف‌ها، جدول‌ها و نام شیت‌ها را همان‌طور که در نقشهٔ فایل آمده به کار ببر.',
    '- اگر درخواست مبهم است یا اطلاعاتش در نقشه نیست، ops را خالی بگذار و در question بپرس.',
    '- محاسبه روی ستون‌ها را با formula بده، نه با حدس عدد.',
    '- سطری که در نقشه نمایش داده نشده را حدس نزن؛ یا با formula کار کن یا در question بپرس.',
    '- برای ساختن فایل تازه از new_xlsx / new_docx استفاده کن؛ فایل باز را تغییر نده.',
    '- اگر کاربر می‌گوید «این را جدول کن» روی یک متن، با new_xlsx جدول بساز.'
  ].join('\n');

  var warnings = (state.warnings && state.warnings.length)
    ? '\n## هشدارهای دور قبل (این‌ها را جبران کن)\n' + state.warnings.slice(-5).map(function (w) { return '- ' + w; }).join('\n') + '\n'
    : '';

  return head + OPS_SPEC + rules + '\n' + warnings + '\n## نقشهٔ فایل فعلی\n' + describeState(state);
}

async function callModel(opts) {
  var settings = opts.settings || loadSettings();
  var base = normalizeBase(settings.baseUrl);

  var body = {
    model: settings.model || DEFAULT_SETTINGS.model,
    messages: [{ role: 'system', content: opts.system }].concat(opts.messages || [])
  };

  var headers = { 'Content-Type': 'application/json' };
  if (settings.apiKey) headers['Authorization'] = 'Bearer ' + settings.apiKey;

  var res = await fetch(base + '/chat/completions', {
    method: 'POST',
    headers: headers,
    body: JSON.stringify(body)
  }).catch(function () {
    throw new Error('به «' + base + '» وصل نشدم. اگر سرویس محلی است، اجرا بودنش را چک کن (ollama serve) و اینکه آدرس با http:// شروع شود.');
  });

  if (!res.ok) {
    var detail = '';
    try { detail = (await res.text()).slice(0, 400); } catch (e) { detail = ''; }
    if (res.status === 401 || res.status === 403) {
      if (isLocalBase(base)) {
        throw new Error('سرویس محلی درخواست را رد کرد (' + res.status + ') — مجوز مبدأ را باز کن: OLLAMA_ORIGINS="*" ollama serve');
      }
      throw new Error('کلید API پذیرفته نشد (' + res.status + '). کلید را در ⚙ بگذار یا درست کن.');
    }
    throw new Error('خطای مدل ' + res.status + ' — ' + detail);
  }

  var data = await res.json();
  var content = data && data.choices && data.choices[0] && data.choices[0].message
    ? data.choices[0].message.content
    : '';
  if (Array.isArray(content)) {
    content = content.map(function (p) { return typeof p === 'string' ? p : (p && p.text) || ''; }).join('');
  }
  if (!content) throw new Error('پاسخ مدل خالی بود');
  return String(content);
}

function parseAgentJson(raw) {
  var text = String(raw || '').trim();
  text = text.replace(/^```(?:json)?/i, '').replace(/```\s*$/, '').trim();
  var start = text.indexOf('{');
  var end = text.lastIndexOf('}');
  if (start !== -1 && end > start) text = text.slice(start, end + 1);
  try {
    var parsed = JSON.parse(text);
    if (!parsed || typeof parsed !== 'object') throw new Error('bad');
    return {
      reply: String(parsed.reply || parsed.message || ''),
      question: parsed.question ? String(parsed.question) : '',
      ops: Array.isArray(parsed.ops) ? parsed.ops : []
    };
  } catch (e) {
    return { reply: String(raw || '').trim(), question: '', ops: [] };
  }
}
