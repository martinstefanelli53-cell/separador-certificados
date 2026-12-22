const $ = id => document.getElementById(id);
const files = { pdf: null, xls: null };
let zipUrl = null;

function reset() {
  $('dl').hidden = true; $('wrap').hidden = true; $('tb').textContent = ''; $('status').textContent = '';
  if (zipUrl) { URL.revokeObjectURL(zipUrl); zipUrl = null; }
}
function setFile(key, drop, f) {
  if (!f) return;
  files[key] = f; reset();
  $(drop).classList.add('full');
  $(drop).querySelector('span').textContent = f.name;
  $('go').disabled = !(files.pdf && files.xls);
}
for (const [key, drop, input] of [['pdf','dPdf','fPdf'], ['xls','dXls','fXls']]) {
  $(input).onchange = e => setFile(key, drop, e.target.files[0]);
  $(drop).ondragover = e => { e.preventDefault(); $(drop).classList.add('over'); };
  $(drop).ondragleave = () => $(drop).classList.remove('over');
  $(drop).ondrop = e => { e.preventDefault(); $(drop).classList.remove('over'); setFile(key, drop, e.dataTransfer.files[0]); };
}
addEventListener('dragover', e => e.preventDefault());
addEventListener('drop', e => e.preventDefault());

const norm = s => String(s).normalize('NFD').replace(/[\u0300-\u036f]/g, '').toUpperCase().replace(/[^A-Z0-9]/g, '');

function cellText(cell) {
  let v = cell.value;
  if (v && typeof v === 'object' && 'result' in v) v = v.result;
  if (v == null) return '';
  if (typeof v === 'object') {
    if (v.richText) v = v.richText.map(r => r.text).join('');
    else if (v.text != null) v = v.text.richText ? v.text.richText.map(r => r.text).join('') : v.text;
    else return '';
  }
  return String(v).trim();
}

async function readExcel(buf) {
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.load(buf);
  const ws = wb.worksheets.find(w => w.name.trim().toLowerCase() === 'base');
  if (!ws) throw new Error('El Excel no tiene una hoja llamada "Base".');
  const need = ['NOMBRE', 'CUIT', 'FACTURA', 'OBSERVACIONES'];
  let header = 0; const col = {};
  for (let r = 1; r <= Math.min(ws.rowCount, 20) && !header; r++) {
    const found = {};
    ws.getRow(r).eachCell((c, i) => found[norm(cellText(c))] = i);
    if (need.every(n => found[n])) { header = r; need.forEach(n => col[n] = found[n]); }
  }
  if (!header) throw new Error('No encontré las columnas ' + need.join(', ') + ' en la hoja "Base".');
  const rows = [];
  for (let r = header + 1; r <= ws.rowCount; r++) {
    const row = { n: r };
    need.forEach(k => row[k] = cellText(ws.getRow(r).getCell(col[k])));
    if (need.some(k => row[k])) rows.push(row);
  }
  return rows;
}

async function readPages(bytes) {
  const doc = await pdfjsLib.getDocument({ data: bytes, isEvalSupported: false }).promise;
  const pages = [];
  for (let p = 1; p <= doc.numPages; p++) {
    $('status').textContent = `Leyendo página ${p} de ${doc.numPages}…`;
    const content = await (await doc.getPage(p)).getTextContent();
    let text = '', prev = null;
    for (const it of content.items) {
      if (!it.str) { if (it.hasEOL) { text += '\n'; prev = null; } continue; }
      const x = it.transform[4], y = it.transform[5];
      if (prev) {
        if (Math.abs(y - prev.y) > 2) text += '\n';
        else if (Math.abs(x - prev.end) > 1) text += ' ';
      }
      text += it.str;
      prev = { y, end: x + it.width };
      if (it.hasEOL) { text += '\n'; prev = null; }
    }
    text = text.toUpperCase().replace(/[\u2010-\u2015\u2212]/g, '-').replace(/[ \t]*([-\/])[ \t]*/g, '$1');
    pages.push({
      text, name: norm(text),
      cuits: new Set((text.match(/(?<!\d)\d{2}[- ]?\d{8}[- ]?\d(?!\d)/g) || []).map(c => c.replace(/\D/g, '')))
    });
  }
  await doc.destroy();
  return pages;
}

// Cada certificado son 2 páginas (ORIGINAL + DUPLICADO).
function makeBlocks(pages) {
  const blocks = [];
  for (let i = 0; i < pages.length; ) {
    const next = pages[i + 1];
    const startsNew = next && /\bORIGINAL\b/.test(next.text) && !/\bDUPLICADO\b/.test(next.text);
    const idx = next && !startsNew ? [i, i + 1] : [i];
    blocks.push(idx);
    i += idx.length;
  }
  return blocks;
}

function match(row, pages, blocks) {
  const m = row.FACTURA.match(/(\d{1,5})\s*[-\u2010-\u2015]\s*(\d{1,8})/);
  if (!m) return { error: `Factura vacía o con formato inválido: "${row.FACTURA}"` };
  const re = new RegExp(`(?<![\\d-])0*${Number(m[1])}-0*${Number(m[2])}(?:/\\d+)?(?![\\d-])`);
  const cuit = row.CUIT.replace(/\D/g, ''), name = norm(row.NOMBRE);
  const byInvoice = blocks.filter(b => b.some(i => re.test(pages[i].text)));
  if (!byInvoice.length) {
    const byCuit = cuit ? pages.flatMap((p, i) => p.cuits.has(cuit) ? [i + 1] : []) : [];
    return { error: 'La factura no aparece en el PDF.' + (byCuit.length ? ` El CUIT sí figura en las páginas ${byCuit.join(', ')}: revisar el número de factura.` : ' El CUIT tampoco aparece.') };
  }
  const notes = [], picked = [];
  for (const b of byInvoice) {
    const hasCuit = cuit.length === 11 && b.some(i => pages[i].cuits.has(cuit));
    const hasName = name.length > 2 && b.some(i => pages[i].name.includes(name));
    if (!hasCuit && !hasName) continue;
    if (!hasName) notes.push('Validado por CUIT (el nombre difiere).');
    else if (!hasCuit) notes.push('Coincide el nombre, pero NO el CUIT: revisar.');
    picked.push(...b);
  }
  if (!picked.length) return { error: `La factura figura en las páginas ${byInvoice.flat().map(i => i + 1).join(', ')}, pero no coinciden ni el CUIT ni el nombre.` };
  return { picked, notes: [...new Set(notes)] };
}

const fileName = s => s.toUpperCase().replace(/[\\\/:*?"<>|\x00-\x1f]+/g, '-').replace(/^[. ]+|[. ]+$/g, '').replace(/\.PDF$/, '');

function addRow(row, state, detail) {
  const tr = document.createElement('tr');
  [row.n, row.FACTURA, row.NOMBRE, state, detail].forEach((v, i) => {
    const td = document.createElement('td'); td.textContent = v; if (i === 3) td.className = state; tr.appendChild(td);
  });
  $('tb').appendChild(tr);
}

async function run() {
  reset();
  $('go').disabled = true;
  try {
    $('status').textContent = 'Leyendo el Excel…';
    const rows = await readExcel(await files.xls.arrayBuffer());
    if (!rows.length) throw new Error('La hoja "Base" no tiene filas de datos.');
    const bytes = new Uint8Array(await files.pdf.arrayBuffer());
    const pages = await readPages(bytes.slice());
    if (!pages.some(p => p.text.trim())) throw new Error('El PDF no tiene texto seleccionable (parece escaneado). Hace falta pasarle OCR antes.');
    const blocks = makeBlocks(pages);
    const src = await PDFLib.PDFDocument.load(bytes);
    const zip = new JSZip(), done = new Set(), log = [];
    let skipped = 0;
    $('wrap').hidden = false;
    for (const row of rows) {
      $('status').textContent = `Procesando fila ${row.n}…`;
      const name = fileName(row.OBSERVACIONES);
      let state, detail;
      if (!name) { state = 'ERROR'; detail = 'OBSERVACIONES está vacío: no hay nombre de archivo.'; }
      else if (done.has(name)) { state = 'SALTEADO'; detail = `${name}.pdf ya fue generado.`; skipped++; }
      else {
        const r = match(row, pages, blocks);
        if (r.error) { state = 'ERROR'; detail = r.error; }
        else {
          const out = await PDFLib.PDFDocument.create();
          (await out.copyPages(src, r.picked)).forEach(p => out.addPage(p));
          zip.file(name + '.pdf', await out.save());
          done.add(name);
          state = 'OK';
          detail = [`${name}.pdf (páginas ${r.picked.map(i => i + 1).join(', ')})`, ...r.notes].join(' ');
        }
      }
      if (state === 'ERROR') log.push(`Fila ${row.n} | ${row.NOMBRE} | CUIT ${row.CUIT} | Factura ${row.FACTURA} | ${detail}`);
      addRow(row, state, detail);
    }
    if (log.length) zip.file('log_errores.txt', log.join('\r\n') + '\r\n');
    const summary = `${done.size} PDF generados, ${skipped} filas salteadas, ${log.length} con error.`;
    if (done.size) {
      $('status').textContent = 'Armando el ZIP…';
      zipUrl = URL.createObjectURL(await zip.generateAsync({ type: 'blob', compression: 'DEFLATE' }));
      $('dl').href = zipUrl; $('dl').download = 'certificados.zip'; $('dl').hidden = false;
      $('status').textContent = summary;
      $('dl').click();
    } else $('status').textContent = 'No se generó ningún PDF. ' + summary;
  } catch (e) {
    console.error(e);
    $('status').textContent = 'Error: ' + (/encrypted/i.test(e.message) || e.name === 'PasswordException'
      ? 'el PDF está protegido. Guardalo sin protección (por ejemplo, "Imprimir como PDF") y volvé a subirlo.' : e.message);
  }
  $('go').disabled = false;
}
$('go').onclick = run;
