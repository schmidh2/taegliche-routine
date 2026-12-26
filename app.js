'use strict';
const $ = id => document.getElementById(id);
const SLOTS = ['morgens', 'mittags', 'abends'];
const KEY = 'taegliche-routine-v1';
const pad = n => String(n).padStart(2, '0');
const dayKey = (d = new Date()) => `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())}`;
const say = t => { $('status').textContent = t; };

// ---------- Speicher (nur auf diesem Gerät) ----------
// days: { "2026-12-26": { morgens: true, mittags: false, abends: false }, ... }
let days = {};
function load() {
  try { days = JSON.parse(localStorage.getItem(KEY) || '{}'); }
  catch { say('Achtung: Gespeicherte Einträge sind nicht lesbar.'); }
}
function save() {
  try { localStorage.setItem(KEY, JSON.stringify(days)); return true; }
  catch { say('Achtung: Speichern ist hier nicht möglich.'); return false; }
}

// ---------- Anzeige ----------
let today = dayKey();
function draw() {
  const now = new Date();
  today = dayKey(now);
  $('weekday').textContent = now.toLocaleDateString('de-DE', { weekday: 'long' });
  $('day').textContent = now.toLocaleDateString('de-DE', { day: 'numeric', month: 'long' });
  for (const s of SLOTS) $(s).setAttribute('aria-pressed', days[today]?.[s] === true);
}
const checkDay = () => { if (dayKey() !== today) { say(''); draw(); } };

for (const s of SLOTS) $(s).addEventListener('click', () => {
  checkDay();
  days[today] = { ...days[today], [s]: !days[today]?.[s] };
  if (save()) say('');
  draw();
});
setInterval(checkDay, 5000);
for (const ev of ['focus', 'pageshow']) addEventListener(ev, checkDay);
document.addEventListener('visibilitychange', () => { if (!document.hidden) checkDay(); });
addEventListener('storage', e => { if (e.key === KEY) { load(); draw(); } });

// ---------- Excel schreiben ----------
function zip(files) {
  const enc = new TextEncoder(), parts = [], dir = [];
  let pos = 0, dirSize = 0;
  const crc = b => { let c = -1; for (const x of b) { c ^= x; for (let k = 0; k < 8; k++) c = (c >>> 1) ^ (0xEDB88320 & -(c & 1)); } return ~c >>> 0; };
  const rec = (...f) => { // [Bytes, Wert]
    const v = new DataView(new ArrayBuffer(f.reduce((n, [w]) => n + w, 0))); let o = 0;
    for (const [w, x] of f) { w === 4 ? v.setUint32(o, x, true) : v.setUint16(o, x, true); o += w; }
    return new Uint8Array(v.buffer);
  };
  for (const [name, text] of Object.entries(files)) {
    const n = enc.encode(name), b = enc.encode(text);
    const info = [[2, 20], [2, 0], [2, 0], [2, 0], [2, 33], [4, crc(b)], [4, b.length], [4, b.length], [2, n.length], [2, 0]];
    const head = rec([4, 0x04034b50], ...info);
    const cen = rec([4, 0x02014b50], [2, 20], ...info, [2, 0], [2, 0], [2, 0], [4, 0], [4, pos]);
    parts.push(head, n, b); dir.push(cen, n);
    pos += head.length + n.length + b.length; dirSize += cen.length + n.length;
  }
  const count = Object.keys(files).length;
  return new Blob([...parts, ...dir, rec([4, 0x06054b50], [2, 0], [2, 0], [2, count], [2, count], [4, dirSize], [4, pos], [2, 0])],
    { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
}

function workbook() {
  const known = [...new Set([...Object.keys(days), today])].sort();
  const text = (ref, t, st) => `<c r="${ref}" s="${st}" t="inlineStr"><is><t>${t}</t></is></c>`;
  const rows = [`<row r="1">${['Datum', 'Wochentag', 'Morgens', 'Mittags', 'Abends', 'Erledigt'].map((h, i) => text('ABCDEF'[i] + 1, h, 1)).join('')}</row>`];
  const [y, m, d] = known[0].split('-').map(Number), last = known.at(-1);
  for (let i = 0, r = 2; ; i++, r++) {
    const date = new Date(y, m - 1, d + i), key = dayKey(date), e = days[key] || {};
    const serial = Date.UTC(y, m - 1, d + i) / 864e5 + 25569;
    rows.push(`<row r="${r}"><c r="A${r}" s="2"><v>${serial}</v></c>${text('B' + r, date.toLocaleDateString('de-DE', { weekday: 'long' }), 0)}`
      + SLOTS.map((s, j) => e[s] ? text('CDE'[j] + r, '✓', 3) : text('CDE'[j] + r, '–', 4)).join('')
      + `<c r="F${r}" s="4"><f>COUNTIF(C${r}:E${r},"✓")</f><v>${SLOTS.filter(s => e[s]).length}</v></c></row>`);
    if (key >= last) break;
  }
  const X = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>', M = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main',
    R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships', P = 'http://schemas.openxmlformats.org/package/2006/',
    T = 'application/vnd.openxmlformats-officedocument.spreadsheetml.';
  return zip({
    '[Content_Types].xml': `${X}<Types xmlns="${P}content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="${T}sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="${T}worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="${T}styles+xml"/></Types>`,
    '_rels/.rels': `${X}<Relationships xmlns="${P}relationships"><Relationship Id="rId1" Type="${R}/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
    'xl/workbook.xml': `${X}<workbook xmlns="${M}" xmlns:r="${R}"><sheets><sheet name="Routine" sheetId="1" r:id="rId1"/></sheets></workbook>`,
    'xl/_rels/workbook.xml.rels': `${X}<Relationships xmlns="${P}relationships"><Relationship Id="rId1" Type="${R}/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="${R}/styles" Target="styles.xml"/></Relationships>`,
    'xl/styles.xml': `${X}<styleSheet xmlns="${M}"><numFmts count="1"><numFmt numFmtId="164" formatCode="dd\\.mm\\.yyyy"/></numFmts><fonts count="3"><font><sz val="11"/><name val="Calibri"/></font><font><b/><sz val="11"/><name val="Calibri"/></font><font><b/><sz val="11"/><color rgb="FF1C7F46"/><name val="Calibri"/></font></fonts><fills count="4"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FFEFE9DF"/></patternFill></fill><fill><patternFill patternType="solid"><fgColor rgb="FFD9F0E1"/></patternFill></fill></fills><borders count="1"><border/></borders><cellStyleXfs count="1"><xf/></cellStyleXfs><cellXfs count="5"><xf xfId="0"/><xf xfId="0" fontId="1" fillId="2" applyFont="1" applyFill="1"/><xf xfId="0" numFmtId="164" applyNumberFormat="1" applyAlignment="1"><alignment horizontal="left"/></xf><xf xfId="0" fontId="2" fillId="3" applyFont="1" applyFill="1" applyAlignment="1"><alignment horizontal="center"/></xf><xf xfId="0" applyAlignment="1"><alignment horizontal="center"/></xf></cellXfs><cellStyles count="1"><cellStyle name="Standard" xfId="0" builtinId="0"/></cellStyles></styleSheet>`,
    'xl/worksheets/sheet1.xml': `${X}<worksheet xmlns="${M}"><sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews><cols><col min="1" max="2" width="14" customWidth="1"/><col min="3" max="6" width="11" customWidth="1"/></cols><sheetData>${rows.join('')}</sheetData></worksheet>`,
  });
}

$('export').addEventListener('click', async () => {
  checkDay();
  const name = `Tägliche Routine ${today}.xlsx`, blob = workbook();
  const file = new File([blob], name, { type: blob.type });
  // Am Handy öffnet sich das Teilen-Menü ("In Dateien sichern", Excel, Mail), am Computer wird heruntergeladen.
  if (matchMedia('(pointer: coarse)').matches && navigator.canShare?.({ files: [file] })) {
    try { await navigator.share({ files: [file] }); return; }
    catch (e) { if (e.name === 'AbortError') return; }
  }
  const a = document.createElement('a');
  a.href = URL.createObjectURL(file); a.download = name; a.click();
  setTimeout(() => URL.revokeObjectURL(a.href), 60000);
});

// ---------- Excel lesen (Wiederherstellen) ----------
async function unzip(buffer) {
  const v = new DataView(buffer), files = {};
  let p = buffer.byteLength - 22;
  while (p >= 0 && v.getUint32(p, true) !== 0x06054b50) p--;
  if (p < 0) throw new Error('kein ZIP');
  let c = v.getUint32(p + 16, true);
  for (let n = v.getUint16(p + 10, true); n > 0; n--) {
    const method = v.getUint16(c + 10, true), size = v.getUint32(c + 20, true);
    const nameLen = v.getUint16(c + 28, true), at = v.getUint32(c + 42, true);
    const name = new TextDecoder().decode(new Uint8Array(buffer, c + 46, nameLen));
    const start = at + 30 + v.getUint16(at + 26, true) + v.getUint16(at + 28, true);
    files[name] = async () => {
      let s = new Blob([new Uint8Array(buffer, start, size)]).stream();
      if (method === 8) s = s.pipeThrough(new DecompressionStream('deflate-raw'));
      return new DOMParser().parseFromString(await new Response(s).text(), 'application/xml');
    };
    c += 46 + nameLen + v.getUint16(c + 30, true) + v.getUint16(c + 32, true);
  }
  return files;
}
async function readWorkbook(file) {
  const files = await unzip(await file.arrayBuffer());
  const all = (el, tag) => [...el.getElementsByTagNameNS('*', tag)];
  const words = el => all(el, 't').map(t => t.textContent).join('');
  const shared = files['xl/sharedStrings.xml'] ? all(await files['xl/sharedStrings.xml'](), 'si').map(words) : [];
  const found = {};
  for (const row of all(await files['xl/worksheets/sheet1.xml'](), 'row')) {
    const cell = {};
    for (const c of all(row, 'c')) {
      const value = all(c, 'v')[0]?.textContent ?? '', type = c.getAttribute('t');
      cell[(c.getAttribute('r') || '').replace(/\d/g, '')] = type === 's' ? shared[value] : type === 'inlineStr' ? words(c) : value;
    }
    const serial = Number(cell.A);
    if (!(serial > 40000 && serial < 80000)) continue;
    const key = new Date((Math.floor(serial) - 25569) * 864e5).toISOString().slice(0, 10);
    found[key] = Object.fromEntries(SLOTS.map((s, i) => [s, cell['CDE'[i]] === '✓']));
  }
  return found;
}
$('restore').addEventListener('click', () => $('file').click());
$('file').addEventListener('change', async () => {
  const file = $('file').files[0];
  $('file').value = '';
  if (!file) return;
  try {
    const found = await readWorkbook(file), keys = Object.keys(found);
    if (!keys.length) return say('In dieser Datei sind keine Einträge.');
    // Nur ergänzen: Vorhandene Häkchen gehen nie verloren.
    for (const k of keys) {
      if (SLOTS.some(s => found[k][s]) || days[k]) days[k] = Object.fromEntries(SLOTS.map(s => [s, found[k][s] || days[k]?.[s] === true]));
    }
    if (save()) say(keys.length === 1 ? '1 Tag übernommen.' : `${keys.length} Tage übernommen.`);
    draw();
  } catch { say('Diese Datei konnte nicht gelesen werden.'); }
});

// ---------- Start ----------
load();
draw();
navigator.storage?.persist?.().catch(() => {});
// Safari und Startbildschirm-App speichern am iPhone getrennt, deshalb der Hinweis vor dem ersten Häkchen.
$('install').hidden = !(/iPhone|iPad/.test(navigator.userAgent) && !navigator.standalone);
if ('serviceWorker' in navigator) navigator.serviceWorker.register('sw.js').catch(() => {});
