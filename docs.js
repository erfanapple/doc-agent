/* docs.js — خواندن، ویرایش و ساختن اسناد (اکسل، ورد، متن) */

var W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
var XML_SPACE = 'http://www.w3.org/XML/1998/namespace';
var XLSX_MIME = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
var DOCX_MIME = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document';

var PPR_ORDER = ['pStyle', 'keepNext', 'keepLines', 'pageBreakBefore', 'framePr', 'widowControl', 'numPr',
  'suppressLineNumbers', 'pBdr', 'shd', 'tabs', 'suppressAutoHyphens', 'kinsoku', 'wordWrap',
  'overflowPunct', 'topLinePunct', 'autoSpaceDE', 'autoSpaceDN', 'bidi', 'adjustRightInd', 'snapToGrid',
  'spacing', 'ind', 'contextualSpacing', 'mirrorIndents', 'suppressOverlap', 'jc', 'textDirection',
  'textAlignment', 'textboxTightWrap', 'outlineLvl', 'divId', 'cnfStyle', 'rPr', 'sectPr'];

var RPR_ORDER = ['rStyle', 'rFonts', 'b', 'bCs', 'i', 'iCs', 'caps', 'smallCaps', 'strike', 'dstrike',
  'outline', 'shadow', 'emboss', 'imprint', 'noProof', 'snapToGrid', 'vanish', 'webHidden', 'color',
  'spacing', 'w', 'kern', 'position', 'sz', 'szCs', 'highlight', 'u', 'effect', 'bdr', 'shd',
  'fitText', 'vertAlign', 'rtl', 'cs', 'em', 'lang'];

var PERSIAN_RE = /[\u0600-\u06FF]/;

function isRtlText(s) { return PERSIAN_RE.test(String(s || '')); }

function esc(s) {
  return String(s === null || s === undefined ? '' : s)
    .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
}

function fmtBytes(n) {
  if (!n && n !== 0) return '';
  if (n < 1024) return n + ' B';
  if (n < 1024 * 1024) return (n / 1024).toFixed(1) + ' KB';
  return (n / (1024 * 1024)).toFixed(1) + ' MB';
}

/* ---------------------------------------------------------------- ورودی */

async function loadSource(file) {
  var name = file.name || 'file';
  var ext = (name.split('.').pop() || '').toLowerCase();
  var buffer = await file.arrayBuffer();
  if (ext === 'xlsx' || ext === 'xlsm') return { kind: 'sheet', name: name, ext: ext, buffer: buffer };
  if (ext === 'csv') return { kind: 'sheet', name: name, ext: ext, buffer: buffer, csv: true };
  if (ext === 'docx') return { kind: 'doc', name: name, ext: ext, buffer: buffer };
  if (['txt', 'md', 'markdown', 'json', 'html', 'tsv'].indexOf(ext) !== -1) {
    return { kind: 'text', name: name, ext: ext, buffer: buffer, text: new TextDecoder().decode(buffer) };
  }
  throw new Error('این فرمت پشتیبانی نمی‌شود: .' + ext);
}

function kindLabel(kind) {
  if (kind === 'sheet') return 'اکسل';
  if (kind === 'doc') return 'ورد';
  return 'متن';
}

function parseCsv(text) {
  var rows = [], row = [], field = '', inQuotes = false;
  for (var i = 0; i < text.length; i++) {
    var ch = text[i];
    if (inQuotes) {
      if (ch === '"') {
        if (text[i + 1] === '"') { field += '"'; i++; } else { inQuotes = false; }
      } else field += ch;
    } else if (ch === '"') inQuotes = true;
    else if (ch === ',') { row.push(field); field = ''; }
    else if (ch === '\n') { row.push(field); rows.push(row); row = []; field = ''; }
    else if (ch !== '\r') field += ch;
  }
  if (field.length || row.length) { row.push(field); rows.push(row); }
  return rows.filter(function (r) { return r.some(function (c) { return String(c).trim() !== ''; }); });
}

/* ------------------------------------------------------- ساخت وضعیت از عملیات */

async function buildState(orig, groups) {
  var state = {
    kind: orig.kind,
    name: orig.name,
    generated: [],
    changes: [],
    warnings: [],
    activeSheet: null
  };

  if (orig.kind === 'sheet') {
    var wb = new ExcelJS.Workbook();
    if (orig.csv) {
      var sheetName = (orig.name || 'Sheet1').replace(/\.csv$/i, '').slice(0, 31) || 'Sheet1';
      var ws0 = wb.addWorksheet(sheetName);
      ws0.addRows(parseCsv(new TextDecoder().decode(orig.buffer)));
    } else {
      await wb.xlsx.load(orig.buffer);
    }
    state.workbook = wb;
    if (wb.worksheets.length) state.activeSheet = wb.worksheets[0].name;
  } else if (orig.kind === 'doc') {
    var zip = await JSZip.loadAsync(orig.buffer);
    var entry = zip.file('word/document.xml');
    if (!entry) throw new Error('فایل ورد معتبر نیست (document.xml پیدا نشد)');
    var xmlStr = await entry.async('string');
    var xmlDoc = new DOMParser().parseFromString(xmlStr, 'application/xml');
    if (xmlDoc.getElementsByTagName('parsererror').length) throw new Error('خواندن ساختار سند ممکن نشد');
    state.zip = zip;
    state.xmlDoc = xmlDoc;
  } else {
    state.text = orig.text || '';
  }

  for (var g = 0; g < groups.length; g++) {
    var ops = groups[g];
    for (var i = 0; i < ops.length; i++) {
      var op = ops[i];
      try {
        await applyOp(state, op);
      } catch (e) {
        state.warnings.push((op && op.op ? op.op : 'عملیات') + ': ' + (e && e.message ? e.message : e));
      }
    }
  }

  if (state.kind === 'sheet' && state.workbook && state.workbook.worksheets.length) {
    var found = sheetByName(state.workbook, state.activeSheet);
    state.activeSheet = (found || state.workbook.worksheets[0]).name;
  }
  return state;
}

async function applyOp(state, op) {
  if (!op || !op.op) return;

  if (op.op === 'new_xlsx') return opNewXlsx(state, op);
  if (op.op === 'new_docx') return opNewDocx(state, op);
  if (op.op === 'new_text') return opNewText(state, op);

  if (state.kind === 'sheet') return applySheetOp(state, op);
  if (state.kind === 'doc') return applyDocOp(state, op);
  if (state.kind === 'text') return applyTextOp(state, op);
  throw new Error('نوع فایل ناشناخته است');
}

/* ---------------------------------------------------------------- اکسل */

function colToNum(letters) {
  var n = 0;
  var s = String(letters || '').toUpperCase();
  for (var i = 0; i < s.length; i++) n = n * 26 + (s.charCodeAt(i) - 64);
  return n;
}

function colName(n) {
  var s = '';
  while (n > 0) {
    var r = (n - 1) % 26;
    s = String.fromCharCode(65 + r) + s;
    n = Math.floor((n - 1) / 26);
  }
  return s;
}

function parseA1(ref) {
  var m = String(ref || '').trim().toUpperCase().match(/^\$?([A-Z]+)\$?(\d+)$/);
  if (!m) throw new Error('آدرس خانه نامعتبر است: ' + ref);
  return { col: colToNum(m[1]), row: parseInt(m[2], 10) };
}

function coerce(v) {
  if (v === null || v === undefined) return null;
  if (typeof v === 'number' || typeof v === 'boolean') return v;
  var s = String(v);
  if (/^-?\d+(\.\d+)?$/.test(s) && !/^0\d/.test(s)) return Number(s);
  return s;
}

function fmtVal(v) {
  var s = v === null || v === undefined ? '' : String(v);
  return s.length > 40 ? s.slice(0, 40) + '…' : s;
}

function sheetByName(wb, name) {
  if (!wb || !wb.worksheets.length) return null;
  if (!name) return wb.worksheets[0];
  var n = String(name).trim();
  var ws = wb.getWorksheet(n);
  if (!ws) {
    var lower = n.toLowerCase();
    for (var i = 0; i < wb.worksheets.length; i++) {
      if (wb.worksheets[i].name.trim().toLowerCase() === lower) { ws = wb.worksheets[i]; break; }
    }
  }
  return ws || null;
}

function needSheet(state, name) {
  if (!state.workbook || !state.workbook.worksheets.length) throw new Error('شیتی در فایل نیست');
  var ws = sheetByName(state.workbook, name);
  if (!ws) throw new Error('شیت «' + name + '» پیدا نشد');
  state.activeSheet = ws.name;
  return ws;
}

async function applySheetOp(state, op) {
  var wb = state.workbook;
  var ws, start, count, rows, name, col;

  switch (op.op) {
    case 'set_cell':
      ws = needSheet(state, op.sheet);
      var cell = ws.getCell(String(op.cell || 'A1').toUpperCase());
      if (op.formula) cell.value = { formula: String(op.formula).replace(/^=/, '') };
      else cell.value = coerce(op.value);
      state.changes.push('خانهٔ ' + String(op.cell || 'A1').toUpperCase() + ' در «' + ws.name + '» ← ' +
        (op.formula ? '=' + op.formula : fmtVal(op.value)));
      break;

    case 'set_range':
      ws = needSheet(state, op.sheet);
      var p = parseA1(op.start || 'A1');
      var values = Array.isArray(op.values) ? op.values : [];
      values.forEach(function (r, ri) {
        var cells = Array.isArray(r) ? r : [r];
        cells.forEach(function (v, ci) {
          if (v === null || v === undefined || v === '') return;
          ws.getCell(p.row + ri, p.col + ci).value = coerce(v);
        });
      });
      state.changes.push(values.length + ' سطر در محدودهٔ ' + (op.start || 'A1') + ' شیت «' + ws.name + '» نوشته شد');
      break;

    case 'set_column_values':
      ws = needSheet(state, op.sheet);
      col = colToNum(String(op.column || 'A').replace(/[^A-Za-z]/g, ''));
      start = Number(op.start_row) || 2;
      var vals = Array.isArray(op.values) ? op.values : [];
      vals.forEach(function (v, i) { ws.getCell(start + i, col).value = coerce(v); });
      state.changes.push(vals.length + ' خانه در ستون ' + colName(col) + ' شیت «' + ws.name + '» از سطر ' + start + ' نوشته شد');
      break;

    case 'append_rows':
      ws = needSheet(state, op.sheet);
      rows = Array.isArray(op.rows) ? op.rows : [];
      var from = ws.rowCount + 1;
      ws.addRows(rows.map(function (r) { return (Array.isArray(r) ? r : [r]).map(coerce); }));
      state.changes.push(rows.length + ' سطر به شیت «' + ws.name + '» اضافه شد (از سطر ' + from + ')');
      break;

    case 'add_sheet':
      name = String(op.name || 'Sheet').slice(0, 31);
      if (wb.getWorksheet(name)) throw new Error('شیت «' + name + '» از قبل هست');
      var added = wb.addWorksheet(name);
      if (Array.isArray(op.headers) && op.headers.length) {
        var hr = added.addRow(op.headers.map(coerce));
        hr.font = { bold: true };
      }
      if (Array.isArray(op.rows)) {
        op.rows.forEach(function (r) { added.addRow((Array.isArray(r) ? r : [r]).map(coerce)); });
      }
      state.activeSheet = added.name;
      state.changes.push('شیت «' + added.name + '» ساخته شد');
      break;

    case 'rename_sheet':
      ws = needSheet(state, op.sheet);
      var oldName = ws.name;
      ws.name = String(op.name || oldName).slice(0, 31);
      state.activeSheet = ws.name;
      state.changes.push('شیت «' + oldName + '» به «' + ws.name + '» تغییر نام داد');
      break;

    case 'delete_sheet':
      ws = needSheet(state, op.sheet);
      if (wb.worksheets.length === 1) throw new Error('تنها شیت فایل را نمی‌شود حذف کرد');
      var goneName = ws.name;
      wb.removeWorksheet(ws.id !== undefined && ws.id !== null ? ws.id : ws.name);
      state.activeSheet = wb.worksheets[0].name;
      state.changes.push('شیت «' + goneName + '» حذف شد');
      break;

    case 'delete_rows':
      ws = needSheet(state, op.sheet);
      start = Number(op.start_row) || 1;
      count = Math.max(1, Number(op.count) || 1);
      ws.spliceRows(start, count);
      state.changes.push(count + ' سطر از سطر ' + start + ' شیت «' + ws.name + '» حذف شد');
      break;

    default:
      throw new Error('این عملیات برای اکسل تعریف نشده: ' + op.op);
  }
}

/* ---------------------------------------------------------------- ورد */

function childByLocal(el, name) {
  if (!el) return null;
  for (var i = 0; i < el.children.length; i++) {
    if (el.children[i].localName === name) return el.children[i];
  }
  return null;
}

function bodyEl(state) {
  if (!state.xmlDoc) throw new Error('سند بارگذاری نشده');
  var body = childByLocal(state.xmlDoc.documentElement, 'body');
  if (!body) throw new Error('ساختار سند پیدا نشد');
  return body;
}

function paragraphs(state) {
  return Array.prototype.filter.call(bodyEl(state).children, function (el) { return el.localName === 'p'; });
}

function tables(state) {
  return Array.prototype.filter.call(bodyEl(state).children, function (el) { return el.localName === 'tbl'; });
}

function textOfElement(el) {
  var out = '';
  var all = el.getElementsByTagName('*');
  for (var i = 0; i < all.length; i++) {
    var node = all[i];
    if (node.localName === 't' && node.namespaceURI === W) out += node.textContent;
    else if (node.localName === 'tab') out += '\t';
    else if (node.localName === 'br') out += '\n';
  }
  return out;
}

function paragraphStyle(p) {
  var pPr = childByLocal(p, 'pPr');
  var st = pPr ? childByLocal(pPr, 'pStyle') : null;
  if (!st) return '';
  return st.getAttributeNS(W, 'val') || st.getAttribute('w:val') || '';
}

function insertOrdered(parent, el, order) {
  var idx = order.indexOf(el.localName);
  if (idx === -1) { parent.appendChild(el); return el; }
  for (var i = 0; i < parent.children.length; i++) {
    var child = parent.children[i];
    var ci = order.indexOf(child.localName);
    if (ci > idx) { parent.insertBefore(el, child); return el; }
  }
  parent.appendChild(el);
  return el;
}

function ensureRunProps(p) {
  var doc = p.ownerDocument;
  var run = childByLocal(p, 'r');
  if (!run) {
    run = doc.createElementNS(W, 'w:r');
    p.appendChild(run);
  }
  var rPr = childByLocal(run, 'rPr');
  if (!rPr) {
    rPr = doc.createElementNS(W, 'w:rPr');
    run.insertBefore(rPr, run.firstChild);
  }
  return rPr;
}

function boldParagraph(p) {
  var rPr = ensureRunProps(p);
  if (!childByLocal(rPr, 'b')) insertOrdered(rPr, p.ownerDocument.createElementNS(W, 'w:b'), RPR_ORDER);
}

function setParagraphText(state, p, text) {
  var doc = state.xmlDoc;
  var keptRPr = null;
  for (var i = 0; i < p.children.length; i++) {
    var child = p.children[i];
    if (child.localName === 'r') {
      var rPr = childByLocal(child, 'rPr');
      if (rPr) { keptRPr = rPr.cloneNode(true); break; }
    }
  }
  Array.prototype.slice.call(p.children).forEach(function (child) {
    if (child.localName !== 'pPr') p.removeChild(child);
  });
  var run = doc.createElementNS(W, 'w:r');
  var rPrEl = keptRPr || doc.createElementNS(W, 'w:rPr');
  var rtlEl = childByLocal(rPrEl, 'rtl');
  if (isRtlText(text) && !rtlEl) {
    insertOrdered(rPrEl, doc.createElementNS(W, 'w:rtl'), RPR_ORDER);
  } else if (!isRtlText(text) && rtlEl) {
    rPrEl.removeChild(rtlEl);
  }
  if (rPrEl.childNodes.length) run.appendChild(rPrEl);
  var t = doc.createElementNS(W, 'w:t');
  t.setAttributeNS(XML_SPACE, 'xml:space', 'preserve');
  t.textContent = text === null || text === undefined ? '' : String(text);
  run.appendChild(t);
  p.appendChild(run);
}

function makeParagraph(state, text, style) {
  var doc = state.xmlDoc;
  var value = text === null || text === undefined ? '' : String(text);
  var p = doc.createElementNS(W, 'w:p');
  var pPr = doc.createElementNS(W, 'w:pPr');
  p.appendChild(pPr);
  var rtl = isRtlText(value);
  if (rtl) insertOrdered(pPr, doc.createElementNS(W, 'w:bidi'), PPR_ORDER);
  var sp = doc.createElementNS(W, 'w:spacing');
  if (style === 'heading1') { sp.setAttributeNS(W, 'w:before', '240'); sp.setAttributeNS(W, 'w:after', '120'); }
  else if (style === 'heading2') { sp.setAttributeNS(W, 'w:before', '200'); sp.setAttributeNS(W, 'w:after', '100'); }
  else { sp.setAttributeNS(W, 'w:before', '0'); sp.setAttributeNS(W, 'w:after', '120'); }
  insertOrdered(pPr, sp, PPR_ORDER);

  var run = doc.createElementNS(W, 'w:r');
  var rPr = doc.createElementNS(W, 'w:rPr');
  if (rtl) insertOrdered(rPr, doc.createElementNS(W, 'w:rtl'), RPR_ORDER);
  if (style === 'heading1' || style === 'heading2') {
    insertOrdered(rPr, doc.createElementNS(W, 'w:b'), RPR_ORDER);
    var sz = doc.createElementNS(W, 'w:sz');
    sz.setAttributeNS(W, 'w:val', style === 'heading1' ? '36' : '30');
    insertOrdered(rPr, sz, RPR_ORDER);
  }
  if (rPr.childNodes.length) run.appendChild(rPr);

  var t = doc.createElementNS(W, 'w:t');
  t.setAttributeNS(XML_SPACE, 'xml:space', 'preserve');
  t.textContent = style === 'bullet' ? '• ' + value : value;
  run.appendChild(t);
  p.appendChild(run);
  return p;
}

function insertBlockAtEnd(state, el) {
  var body = bodyEl(state);
  var sectPr = childByLocal(body, 'sectPr');
  if (sectPr) body.insertBefore(el, sectPr);
  else body.appendChild(el);
}

function makeTable(state, headers, rows) {
  var doc = state.xmlDoc;
  var hs = Array.isArray(headers) ? headers : [];
  var rs = Array.isArray(rows) ? rows : [];
  var cols = hs.length;
  if (!cols && rs.length) cols = (Array.isArray(rs[0]) ? rs[0].length : 1);
  if (!cols) cols = 1;
  var width = Math.floor(9000 / cols);

  var tbl = doc.createElementNS(W, 'w:tbl');
  var tblPr = doc.createElementNS(W, 'w:tblPr');
  var tblW = doc.createElementNS(W, 'w:tblW');
  tblW.setAttributeNS(W, 'w:w', '0');
  tblW.setAttributeNS(W, 'w:type', 'auto');
  tblPr.appendChild(tblW);
  var borders = doc.createElementNS(W, 'w:tblBorders');
  ['top', 'left', 'bottom', 'right', 'insideH', 'insideV'].forEach(function (side) {
    var b = doc.createElementNS(W, 'w:' + side);
    b.setAttributeNS(W, 'w:val', 'single');
    b.setAttributeNS(W, 'w:sz', '4');
    b.setAttributeNS(W, 'w:space', '0');
    b.setAttributeNS(W, 'w:color', 'auto');
    borders.appendChild(b);
  });
  tblPr.appendChild(borders);
  tbl.appendChild(tblPr);

  var grid = doc.createElementNS(W, 'w:tblGrid');
  for (var i = 0; i < cols; i++) {
    var gc = doc.createElementNS(W, 'w:gridCol');
    gc.setAttributeNS(W, 'w:w', String(width));
    grid.appendChild(gc);
  }
  tbl.appendChild(grid);

  function addRow(cells, head) {
    var tr = doc.createElementNS(W, 'w:tr');
    for (var c = 0; c < cols; c++) {
      var tc = doc.createElementNS(W, 'w:tc');
      var tcPr = doc.createElementNS(W, 'w:tcPr');
      var tcW = doc.createElementNS(W, 'w:tcW');
      tcW.setAttributeNS(W, 'w:w', String(width));
      tcW.setAttributeNS(W, 'w:type', 'dxa');
      tcPr.appendChild(tcW);
      tc.appendChild(tcPr);
      var value = (cells || [])[c];
      var p = makeParagraph(state, value === null || value === undefined ? '' : String(value), 'normal');
      if (head) boldParagraph(p);
      tc.appendChild(p);
      tr.appendChild(tc);
    }
    tbl.appendChild(tr);
  }

  if (hs.length) addRow(hs, true);
  rs.forEach(function (r) { addRow(Array.isArray(r) ? r : [r], false); });
  return tbl;
}

async function applyDocOp(state, op) {
  var ps, index, target, text, found, replaced;

  switch (op.op) {
    case 'replace_paragraph':
      ps = paragraphs(state);
      index = Number(op.index);
      if (!(index >= 0 && index < ps.length)) throw new Error('پاراگراف شمارهٔ ' + op.index + ' وجود ندارد');
      setParagraphText(state, ps[index], String(op.text === undefined ? '' : op.text));
      state.changes.push('پاراگراف ' + index + ' بازنویسی شد');
      break;

    case 'delete_paragraph':
      ps = paragraphs(state);
      index = Number(op.index);
      if (!(index >= 0 && index < ps.length)) throw new Error('پاراگراف شمارهٔ ' + op.index + ' وجود ندارد');
      ps[index].parentNode.removeChild(ps[index]);
      state.changes.push('پاراگراف ' + index + ' حذف شد');
      break;

    case 'insert_paragraph':
      ps = paragraphs(state);
      text = String(op.text === undefined ? '' : op.text);
      var newP = makeParagraph(state, text, op.style || 'normal');
      var after = typeof op.after_index === 'number' ? op.after_index : ps.length - 1;
      if (!ps.length) insertBlockAtEnd(state, newP);
      else if (after < 0) ps[0].parentNode.insertBefore(newP, ps[0]);
      else if (after >= ps.length) insertBlockAtEnd(state, newP);
      else ps[after].parentNode.insertBefore(newP, ps[after].nextSibling);
      state.changes.push('یک پاراگراف جدید اضافه شد');
      break;

    case 'append_paragraph':
      insertBlockAtEnd(state, makeParagraph(state, String(op.text === undefined ? '' : op.text), op.style || 'normal'));
      state.changes.push('پاراگراف جدید به انتهای سند اضافه شد');
      break;

    case 'replace_text':
      found = String(op.find === undefined ? '' : op.find);
      if (!found) throw new Error('متن جست‌وجو خالی است');
      replaced = String(op.replace === undefined ? '' : op.replace);
      var count = 0;
      paragraphs(state).forEach(function (p) {
        var t = textOfElement(p);
        if (t.indexOf(found) !== -1) {
          setParagraphText(state, p, t.split(found).join(replaced));
          count++;
        }
      });
      tables(state).forEach(function (tbl) {
        var all = Array.prototype.slice.call(tbl.getElementsByTagName('*'));
        for (var i = 0; i < all.length; i++) {
          if (all[i].localName !== 'p' || all[i].namespaceURI !== W) continue;
          var t = textOfElement(all[i]);
          if (t.indexOf(found) !== -1) {
            setParagraphText(state, all[i], t.split(found).join(replaced));
            count++;
          }
        }
      });
      if (!count) throw new Error('این متن در سند پیدا نشد: «' + found.slice(0, 40) + '»');
      state.changes.push(count + ' جای «' + found.slice(0, 30) + '» به «' + replaced.slice(0, 30) + '» تغییر کرد');
      break;

    case 'insert_table':
      ps = paragraphs(state);
      var tbl2 = makeTable(state, op.headers, op.rows);
      if (ps.length) {
        var idx2 = typeof op.after_index === 'number' ? op.after_index : ps.length - 1;
        if (idx2 >= 0 && idx2 < ps.length) ps[idx2].parentNode.insertBefore(tbl2, ps[idx2].nextSibling);
        else insertBlockAtEnd(state, tbl2);
      } else {
        insertBlockAtEnd(state, tbl2);
      }
      var rowCount = Array.isArray(op.rows) ? op.rows.length : 0;
      state.changes.push('جدول با ' + rowCount + ' سطر به سند اضافه شد');
      break;

    case 'set_table_cell':
      var tbls = tables(state);
      var ti = Number(op.table) || 0;
      if (!tbls[ti]) throw new Error('جدول شمارهٔ ' + ti + ' در سند نیست');
      var trs = Array.prototype.filter.call(tbls[ti].children, function (el) { return el.localName === 'tr'; });
      var ri = Number(op.row) || 0;
      if (!trs[ri]) throw new Error('سطر ' + ri + ' در جدول ' + ti + ' نیست');
      var tcs = Array.prototype.filter.call(trs[ri].children, function (el) { return el.localName === 'tc'; });
      var ci = Number(op.col) || 0;
      if (!tcs[ci]) throw new Error('ستون ' + ci + ' در جدول ' + ti + ' نیست');
      var cps = Array.prototype.filter.call(tcs[ci].children, function (el) { return el.localName === 'p'; });
      if (cps.length) setParagraphText(state, cps[0], String(op.text === undefined ? '' : op.text));
      else tcs[ci].appendChild(makeParagraph(state, String(op.text === undefined ? '' : op.text), 'normal'));
      state.changes.push('جدول ' + ti + '، ردیف ' + ri + '، ستون ' + ci + ' ← ' + fmtVal(op.text));
      break;

    default:
      throw new Error('این عملیات برای ورد تعریف نشده: ' + op.op);
  }
}

/* ---------------------------------------------------------------- متن */

function applyTextOp(state, op) {
  switch (op.op) {
    case 'replace_text':
      var find = String(op.find === undefined ? '' : op.find);
      if (!find) throw new Error('متن جست‌وجو خالی است');
      if ((state.text || '').indexOf(find) === -1) throw new Error('این متن در فایل پیدا نشد: «' + find.slice(0, 40) + '»');
      state.text = state.text.split(find).join(String(op.replace === undefined ? '' : op.replace));
      state.changes.push('متن «' + find.slice(0, 30) + '» جایگزین شد');
      break;

    case 'append_text':
      var extra = String(op.text === undefined ? '' : op.text);
      var base = state.text || '';
      state.text = base + (base && !/\n$/.test(base) ? '\n' : '') + extra;
      state.changes.push('متن به انتهای فایل اضافه شد');
      break;

    case 'set_text':
      state.text = String(op.text === undefined ? '' : op.text);
      state.changes.push('کل متن بازنویسی شد');
      break;

    default:
      throw new Error('این عملیات برای فایل متنی تعریف نشده: ' + op.op);
  }
}

/* ------------------------------------------------------------ فایل جدید */

function safeName(name, fallback) {
  var n = String(name || fallback || 'file').replace(/[\\/:*?"<>|]/g, '-').trim();
  var ext = '.' + String(fallback || '').split('.').pop();
  if (!/\.[A-Za-z0-9]{2,5}$/.test(n)) n += ext;
  return n;
}

async function opNewXlsx(state, op) {
  var wb = new ExcelJS.Workbook();
  var sheets = Array.isArray(op.sheets) && op.sheets.length
    ? op.sheets
    : [{ name: 'Sheet1', headers: op.headers, rows: op.rows }];

  sheets.forEach(function (s, i) {
    var ws = wb.addWorksheet(String((s && s.name) || 'Sheet' + (i + 1)).slice(0, 31));
    if (s && Array.isArray(s.headers) && s.headers.length) {
      var hr = ws.addRow(s.headers.map(coerce));
      hr.font = { bold: true };
    }
    if (s && Array.isArray(s.rows)) {
      s.rows.forEach(function (r) { ws.addRow((Array.isArray(r) ? r : [r]).map(coerce)); });
    }
  });

  var buf = await wb.xlsx.writeBuffer();
  var name = safeName(op.filename, 'جدول.xlsx');
  state.generated.push({ name: name, mime: XLSX_MIME, blob: new Blob([buf], { type: XLSX_MIME }), size: buf.byteLength });
  state.changes.push('فایل اکسل «' + name + '» ساخته شد');
}

function paraXml(text, opts) {
  opts = opts || {};
  var value = text === null || text === undefined ? '' : String(text);
  var rtl = isRtlText(value);
  var half = opts.size ? Math.round(opts.size * 2) : 0;
  var rPr = (opts.bold ? '<w:b/>' : '') + (half ? '<w:sz w:val="' + half + '"/>' : '') + (rtl ? '<w:rtl/>' : '');
  var pPr = (rtl ? '<w:bidi/>' : '') +
    '<w:spacing w:before="' + (opts.before || 0) + '" w:after="' + (opts.after === undefined ? 120 : opts.after) + '"/>';
  var run = value === '' ? '' : '<w:r>' + (rPr ? '<w:rPr>' + rPr + '</w:rPr>' : '') +
    '<w:t xml:space="preserve">' + esc(value) + '</w:t></w:r>';
  return '<w:p><w:pPr>' + pPr + '</w:pPr>' + run + '</w:p>';
}

function tableXml(headers, rows) {
  var hs = Array.isArray(headers) ? headers : [];
  var rs = Array.isArray(rows) ? rows : [];
  var cols = hs.length;
  if (!cols && rs.length) cols = Array.isArray(rs[0]) ? rs[0].length : 1;
  if (!cols) cols = 1;
  var width = Math.floor(9000 / cols);
  var border = 'w:val="single" w:sz="4" w:space="0" w:color="auto"';

  var xml = '<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/><w:tblBorders>' +
    '<w:top ' + border + '/><w:left ' + border + '/><w:bottom ' + border + '/><w:right ' + border + '/>' +
    '<w:insideH ' + border + '/><w:insideV ' + border + '/></w:tblBorders></w:tblPr><w:tblGrid>';
  for (var i = 0; i < cols; i++) xml += '<w:gridCol w:w="' + width + '"/>';
  xml += '</w:tblGrid>';

  function rowXml(cells, head) {
    var out = '<w:tr>';
    for (var c = 0; c < cols; c++) {
      var value = (cells || [])[c];
      out += '<w:tc><w:tcPr><w:tcW w:w="' + width + '" w:type="dxa"/></w:tcPr>' +
        paraXml(value === null || value === undefined ? '' : String(value), { bold: head, after: 40 }) + '</w:tc>';
    }
    return out + '</w:tr>';
  }

  if (hs.length) xml += rowXml(hs, true);
  rs.forEach(function (r) { xml += rowXml(Array.isArray(r) ? r : [r], false); });
  return xml + '</w:tbl>';
}

function docxDocumentXml(inner) {
  return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<w:document xmlns:w="' + W + '"><w:body>' + inner +
    '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/>' +
    '<w:pgMar w:top="1134" w:right="1134" w:bottom="1134" w:left="1134" w:header="708" w:footer="708" w:gutter="0"/>' +
    '</w:sectPr></w:body></w:document>';
}

async function buildDocxBlob(documentXml) {
  var zip = new JSZip();
  zip.file('[Content_Types].xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
    '<Default Extension="xml" ContentType="application/xml"/>' +
    '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>' +
    '</Types>');
  zip.folder('_rels').file('.rels', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>' +
    '</Relationships>');
  zip.folder('word').file('document.xml', documentXml);
  return zip.generateAsync({ type: 'blob', mimeType: DOCX_MIME, compression: 'DEFLATE' });
}

async function opNewDocx(state, op) {
  var blocks = Array.isArray(op.blocks) ? op.blocks : [];
  var inner = '';
  if (op.title) inner += paraXml(String(op.title), { size: 18, bold: true, after: 200 });

  blocks.forEach(function (b) {
    if (!b) return;
    var type = String(b.type || 'p');
    if (type === 'table') {
      inner += tableXml(b.headers, b.rows);
      inner += paraXml('', { after: 60 });
    } else if (type === 'h1') inner += paraXml(String(b.text || ''), { size: 16, bold: true, before: 240, after: 120 });
    else if (type === 'h2') inner += paraXml(String(b.text || ''), { size: 14, bold: true, before: 200, after: 100 });
    else if (type === 'bullet') inner += paraXml('• ' + String(b.text || ''), { after: 60 });
    else inner += paraXml(String(b.text || ''), { after: 120 });
  });

  var blob = await buildDocxBlob(docxDocumentXml(inner));
  var name = safeName(op.filename, 'سند.docx');
  state.generated.push({ name: name, mime: DOCX_MIME, blob: blob, size: blob.size });
  state.changes.push('فایل ورد «' + name + '» ساخته شد');
}

function opNewText(state, op) {
  var name = safeName(op.filename, 'متن.txt');
  var blob = new Blob([String(op.text === undefined ? '' : op.text)], { type: 'text/plain;charset=utf-8' });
  state.generated.push({ name: name, mime: 'text/plain', blob: blob, size: blob.size });
  state.changes.push('فایل متنی «' + name + '» ساخته شد');
}

/* ------------------------------------------------------------ خروجی فایل */

async function mainFile(state, orig) {
  if (orig.kind === 'sheet') {
    var buf = await state.workbook.xlsx.writeBuffer();
    var baseName = orig.name.replace(/\.[^.]+$/, '');
    return {
      name: orig.csv ? baseName + '.xlsx' : orig.name,
      mime: XLSX_MIME,
      blob: new Blob([buf], { type: XLSX_MIME })
    };
  }
  if (orig.kind === 'doc') {
    var xml = new XMLSerializer().serializeToString(state.xmlDoc);
    state.zip.file('word/document.xml', xml);
    var blob = await state.zip.generateAsync({ type: 'blob', mimeType: DOCX_MIME, compression: 'DEFLATE' });
    return { name: orig.name, mime: DOCX_MIME, blob: blob };
  }
  return {
    name: orig.name,
    mime: 'text/plain',
    blob: new Blob([state.text || ''], { type: 'text/plain;charset=utf-8' })
  };
}

/* ------------------------------------------------- نقشهٔ سند برای مدل */

var MAX_ROWS = 80;
var MAX_SHEETS = 5;
var MAX_COLS = 15;
var MAX_PARAS = 250;
var MAX_TABLES = 4;
var MAX_TABLE_ROWS = 15;

function cellText(cell) {
  var v = cell.value;
  if (v === null || v === undefined) return '';
  if (v instanceof Date) return v.toISOString().slice(0, 10);
  if (typeof v === 'object') {
    if (v.formula || v.sharedFormula) return '=' + (v.formula || v.sharedFormula);
    if (v.richText) return v.richText.map(function (r) { return r.text; }).join('');
    if (v.text !== undefined) return String(v.text);
    if (v.result !== undefined) return String(v.result);
    if (v.hyperlink) return String(v.text || v.hyperlink);
    return '';
  }
  return String(v);
}

function describeState(state) {
  if (state.kind === 'sheet') return describeWorkbook(state);
  if (state.kind === 'doc') return describeDocx(state);
  return describeText(state);
}

function describeWorkbook(state) {
  var wb = state.workbook;
  if (!wb || !wb.worksheets.length) return 'فایل اکسل خالی است.';
  var lines = [];
  lines.push('شیت‌ها: ' + wb.worksheets.map(function (w) { return '«' + w.name + '»'; }).join('، '));

  wb.worksheets.slice(0, MAX_SHEETS).forEach(function (ws) {
    var nRows = ws.rowCount || 0;
    var nCols = ws.columnCount || 0;
    lines.push('');
    lines.push('### شیت «' + ws.name + '» — ' + nRows + ' سطر × ' + nCols + ' ستون (ستون اول = A)');
    var maxRow = Math.min(nRows, MAX_ROWS);
    var maxCol = Math.min(Math.max(nCols, 1), MAX_COLS);
    for (var r = 1; r <= maxRow; r++) {
      var row = ws.getRow(r);
      var vals = [];
      for (var c = 1; c <= maxCol; c++) vals.push(cellText(row.getCell(c)));
      if (vals.every(function (v) { return v === ''; })) continue;
      while (vals.length > 1 && vals[vals.length - 1] === '') vals.pop();
      lines.push('سطر ' + r + ': ' + vals.join(' | '));
    }
    if (nRows > maxRow) lines.push('… (' + (nRows - maxRow) + ' سطر دیگر نمایش داده نشد)');
    if (nCols > maxCol) lines.push('… (' + (nCols - maxCol) + ' ستون دیگر)');
  });

  if (wb.worksheets.length > MAX_SHEETS) lines.push('… و ' + (wb.worksheets.length - MAX_SHEETS) + ' شیت دیگر');
  return lines.join('\n');
}

function describeDocx(state) {
  var ps = paragraphs(state);
  var tbls = tables(state);
  var lines = [];
  lines.push('تعداد پاراگراف: ' + ps.length + ' — تعداد جدول: ' + tbls.length);
  lines.push('');
  lines.push('### پاراگراف‌ها');

  ps.slice(0, MAX_PARAS).forEach(function (p, i) {
    var st = paragraphStyle(p);
    var txt = textOfElement(p).replace(/\s+/g, ' ').trim();
    lines.push('[' + i + ']' + (st ? ' (' + st + ')' : '') + ' ' + txt);
  });
  if (ps.length > MAX_PARAS) lines.push('… (' + (ps.length - MAX_PARAS) + ' پاراگراف دیگر)');

  if (tbls.length) {
    lines.push('');
    lines.push('### جدول‌ها');
    tbls.slice(0, MAX_TABLES).forEach(function (tbl, ti) {
      var trs = Array.prototype.filter.call(tbl.children, function (el) { return el.localName === 'tr'; });
      lines.push('جدول ' + ti + ': ' + trs.length + ' سطر');
      trs.slice(0, MAX_TABLE_ROWS).forEach(function (tr, ri) {
        var tcs = Array.prototype.filter.call(tr.children, function (el) { return el.localName === 'tc'; });
        lines.push('  ردیف ' + ri + ': ' + tcs.map(function (tc) {
          return textOfElement(tc).replace(/\s+/g, ' ').trim();
        }).join(' | '));
      });
      if (trs.length > MAX_TABLE_ROWS) lines.push('  … (' + (trs.length - MAX_TABLE_ROWS) + ' سطر دیگر)');
    });
  }
  return lines.join('\n');
}

function describeText(state) {
  var text = state.text || '';
  var lines = text.split('\n');
  var out = ['تعداد خطوط: ' + lines.length, ''];
  var shown = Math.min(lines.length, 400);
  for (var i = 0; i < shown; i++) out.push('[' + (i + 1) + '] ' + lines[i]);
  if (lines.length > shown) out.push('… (' + (lines.length - shown) + ' خط دیگر)');
  return out.join('\n');
}

/* ------------------------------------------------------------- پیش‌نمایش */

function previewHtml(state) {
  if (state.kind === 'sheet') return previewSheet(state);
  if (state.kind === 'doc') return previewDocx(state);
  return '<pre class="text-page">' + esc((state.text || '').slice(0, 20000)) + '</pre>';
}

function previewSheet(state) {
  var wb = state.workbook;
  if (!wb || !wb.worksheets.length) return '<p class="empty">شیتی وجود ندارد</p>';
  var ws = sheetByName(wb, state.activeSheet) || wb.worksheets[0];
  var maxRow = Math.min(ws.rowCount || 0, 40);
  var maxCol = Math.min(Math.max(ws.columnCount || 1, 1), 14);

  var html = '<div class="preview-head"><strong>' + esc(ws.name) + '</strong><span>' +
    (ws.rowCount || 0) + ' سطر × ' + (ws.columnCount || 0) + ' ستون</span></div>';

  if (wb.worksheets.length > 1) {
    html += '<div class="sheet-list">' + wb.worksheets.map(function (w) {
      return '<span class="badge">' + esc(w.name) + '</span>';
    }).join('') + '</div>';
  }

  html += '<div class="table-wrap"><table class="grid"><thead><tr><th></th>';
  for (var c = 1; c <= maxCol; c++) html += '<th>' + colName(c) + '</th>';
  html += '</tr></thead><tbody>';
  for (var r = 1; r <= maxRow; r++) {
    var row = ws.getRow(r);
    html += '<tr><th>' + r + '</th>';
    for (var cc = 1; cc <= maxCol; cc++) {
      html += '<td>' + esc(cellText(row.getCell(cc)).slice(0, 60)) + '</td>';
    }
    html += '</tr>';
  }
  html += '</tbody></table></div>';
  return html;
}

function previewDocx(state) {
  var body = bodyEl(state);
  var html = '<div class="doc-page">';
  Array.prototype.forEach.call(body.children, function (block) {
    if (block.localName === 'p') {
      var txt = textOfElement(block).replace(/\s+$/, '');
      if (!txt.trim()) { html += '<div class="doc-gap"></div>'; return; }
      var st = paragraphStyle(block).toLowerCase();
      var cls = st.indexOf('heading1') !== -1 || st === 'title' ? 'h1'
        : st.indexOf('heading2') !== -1 ? 'h2'
          : st.indexOf('heading') !== -1 ? 'h3' : '';
      html += '<p class="' + cls + '" dir="' + (isRtlText(txt) ? 'rtl' : 'ltr') + '">' + esc(txt) + '</p>';
    } else if (block.localName === 'tbl') {
      var trs = Array.prototype.filter.call(block.children, function (el) { return el.localName === 'tr'; });
      html += '<table>';
      trs.forEach(function (tr) {
        var tcs = Array.prototype.filter.call(tr.children, function (el) { return el.localName === 'tc'; });
        html += '<tr>' + tcs.map(function (tc) {
          return '<td>' + esc(textOfElement(tc).trim()) + '</td>';
        }).join('') + '</tr>';
      });
      html += '</table>';
    }
  });
  html += '</div>';
  return html;
}
