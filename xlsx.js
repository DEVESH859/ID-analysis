// Focused XLSX reader for ordinary Excel worksheets. All parsing stays in the browser.
const decoder = new TextDecoder();
const MAX_UNCOMPRESSED = 50 * 1024 * 1024;
const MAX_TOTAL_UNCOMPRESSED = 100 * 1024 * 1024;

async function unzip(arrayBuffer) {
  const data = new Uint8Array(arrayBuffer);
  const view = new DataView(arrayBuffer);
  let end = -1;
  for (let i = data.length - 22; i >= Math.max(0, data.length - 65557); i--) {
    if (view.getUint32(i, true) === 0x06054b50) { end = i; break; }
  }
  if (end < 0) throw new Error('This is not a valid .xlsx file.');
  const count = view.getUint16(end + 10, true);
  if (count > 5000) throw new Error('Excel file has too many entries.');
  let offset = view.getUint32(end + 16, true);
  const files = new Map();
  let totalUncompressed = 0;
  for (let i = 0; i < count; i++) {
    if (view.getUint32(offset, true) !== 0x02014b50) throw new Error('Invalid Excel ZIP directory.');
    const method = view.getUint16(offset + 10, true);
    const compressedSize = view.getUint32(offset + 20, true);
    const uncompressedSize = view.getUint32(offset + 24, true);
    const nameLength = view.getUint16(offset + 28, true);
    const extraLength = view.getUint16(offset + 30, true);
    const commentLength = view.getUint16(offset + 32, true);
    const localOffset = view.getUint32(offset + 42, true);
    const name = decoder.decode(data.subarray(offset + 46, offset + 46 + nameLength));
    offset += 46 + nameLength + extraLength + commentLength;
    if (!name.endsWith('.xml') && !name.endsWith('.rels')) continue;
    if (uncompressedSize > MAX_UNCOMPRESSED) throw new Error('Excel sheet is too large.');
    totalUncompressed += uncompressedSize;
    if (totalUncompressed > MAX_TOTAL_UNCOMPRESSED) throw new Error('Excel workbook is too large.');
    if (view.getUint32(localOffset, true) !== 0x04034b50) throw new Error('Invalid Excel ZIP entry.');
    const start = localOffset + 30 + view.getUint16(localOffset + 26, true) + view.getUint16(localOffset + 28, true);
    const compressed = data.subarray(start, start + compressedSize);
    if (start + compressedSize > data.length) throw new Error('Incomplete Excel ZIP entry.');
    let bytes;
    if (method === 0) bytes = compressed;
    else if (method === 8) {
      const stream = new Blob([compressed]).stream().pipeThrough(new DecompressionStream('deflate-raw'));
      bytes = new Uint8Array(await new Response(stream).arrayBuffer());
    } else throw new Error('Unsupported Excel compression method.');
    if (bytes.length !== uncompressedSize) throw new Error('Incomplete Excel sheet.');
    files.set(name.replace(/^\/+/, ''), decoder.decode(bytes));
  }
  return files;
}

function xml(source) {
  const doc = new DOMParser().parseFromString(source, 'application/xml');
  if (doc.querySelector('parsererror')) throw new Error('Invalid Excel XML.');
  return doc;
}
function nodes(parent, name) { return [...parent.getElementsByTagNameNS('*', name)]; }
function text(node, name) { return nodes(node, name)[0]?.textContent ?? ''; }
function columnIndex(ref) {
  let n = 0;
  for (const char of (ref.match(/^[A-Z]+/i)?.[0] || '')) n = n * 26 + char.toUpperCase().charCodeAt(0) - 64;
  return n - 1;
}
function dateFromSerial(value) {
  const ms = Math.round((Number(value) - 25569) * 86400000);
  return Number.isFinite(ms) ? new Date(ms).toISOString().slice(0, 10) : value;
}

export async function readXlsx(file) {
  const files = await unzip(await file.arrayBuffer());
  const workbookSource = files.get('xl/workbook.xml');
  if (!workbookSource) throw new Error('Excel workbook.xml is missing.');
  const workbook = xml(workbookSource);
  const sheets = nodes(workbook, 'sheet');
  if (!sheets.length) throw new Error('No worksheet found.');
  const relsSource = files.get('xl/_rels/workbook.xml.rels');
  if (!relsSource) throw new Error('Excel worksheet links are missing.');
  const rels = new Map(nodes(xml(relsSource), 'Relationship').map(r => [r.getAttribute('Id'), r.getAttribute('Target')]));
  const sharedSource = files.get('xl/sharedStrings.xml');
  const shared = sharedSource ? nodes(xml(sharedSource), 'si').map(si => si.textContent || '') : [];
  let best = null;
  for (const sheet of sheets) {
    const id = sheet.getAttribute('r:id') || sheet.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'id');
    let target = rels.get(id);
    if (!target) continue;
    target = target.startsWith('/') ? target.slice(1) : 'xl/' + target.replace(/^\.\//, '');
    const source = files.get(target);
    if (!source) continue;
    const doc = xml(source);
    const rows = nodes(doc, 'sheetData').flatMap(n => nodes(n, 'row')).map(row => {
      const values = [];
      for (const cell of nodes(row, 'c')) {
        const index = columnIndex(cell.getAttribute('r') || '');
        if (index < 0 || index > 500) continue;
        const type = cell.getAttribute('t');
        const raw = text(cell, 'v');
        let value = type === 'inlineStr' ? text(cell, 'is') : type === 's' ? shared[Number(raw)] : raw;
        if (type !== 's' && type !== 'inlineStr' && type !== 'str' && type !== 'e' && raw !== '') {
          const number = Number(raw);
          if (Number.isFinite(number)) value = number;
        }
        values[index] = value ?? '';
      }
      return values;
    }).filter(row => row.some(value => value !== '' && value != null));
    if (!rows.length) continue;
    const headers = rows[0].map(v => String(v ?? '').trim());
    const score = Number(headers.some(h => /\bid$/i.test(h))) +
      ['Email', 'Full Name'].filter(h => headers.some(x => x.toLowerCase() === h.toLowerCase())).length;
    if (!best || score > best.score) best = {score, headers, rows: rows.slice(1), sheetName: sheet.getAttribute('name')};
  }
  const idHeader = best?.headers.find(h => /\bid$/i.test(h));
  if (!best || best.score < 2 || !idHeader) {
    throw new Error('No sheet with an ID column and student details was found.');
  }
  const records = best.rows.map(row => Object.fromEntries(best.headers.map((header, index) => {
    let value = row[index] ?? '';
    if (typeof value === 'number' && /date of birth|^dob$|^date$/i.test(header)) value = dateFromSerial(value);
    return [header, String(value).trim()];
  }))).filter(record => record[idHeader] || Object.values(record).some(Boolean));
  return {headers: best.headers, records, sheetName: best.sheetName};
}

// Attachment lists may have only an ID column, with no name or email column.
export async function readIdsFromXlsx(file) {
  const files = await unzip(await file.arrayBuffer());
  const sharedSource = files.get('xl/sharedStrings.xml');
  const shared = sharedSource ? nodes(xml(sharedSource), 'si').map(si => si.textContent || '') : [];
  const ids = new Set();
  for (const [path, source] of files) {
    if (!/^xl\/worksheets\/[^/]+\.xml$/.test(path)) continue;
    const doc = xml(source);
    const rows = nodes(doc, 'sheetData').flatMap(n => nodes(n, 'row')).map(row => {
      const values = [];
      for (const cell of nodes(row, 'c')) {
        const index = columnIndex(cell.getAttribute('r') || '');
        if (index < 0 || index > 500) continue;
        const type = cell.getAttribute('t');
        const raw = text(cell, 'v');
        values[index] = type === 'inlineStr' ? text(cell, 'is') : type === 's' ? shared[Number(raw)] : raw;
      }
      return values;
    });
    const headerRow = rows.findIndex(row => row.some(value => /\bid$/i.test(String(value || '').trim())));
    const idColumn = headerRow < 0 ? -1 : rows[headerRow].findIndex(value => /\bid$/i.test(String(value || '').trim()));
    for (const row of rows.slice(headerRow < 0 ? 0 : headerRow + 1)) {
      const values = idColumn < 0 ? row : [row[idColumn]];
      for (const value of values) {
        const id = String(value || '').trim().toUpperCase();
        if (/^[A-Z0-9]{8}$/.test(id)) ids.add(id);
      }
    }
  }
  return [...ids];
}
