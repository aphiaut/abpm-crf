// Read the Data sheet before every write so existing rows are preserved.
let dataFileHandle = null;
const DATA_FILENAME = 'ABPM_data.xlsx';

async function readWorkbookRows(file, headers) {
  if (file.size === 0) return [];
  const bytes = new Uint8Array(await file.arrayBuffer());
  const view = new DataView(bytes.buffer);
  const decoder = new TextDecoder();
  let end = bytes.length - 22;
  for (; end >= Math.max(0, bytes.length - 65557); end--) {
    if (view.getUint32(end, true) === 0x06054b50 && end + 22 + view.getUint16(end + 20, true) === bytes.length) break;
  }
  if (end < 0 || view.getUint32(end, true) !== 0x06054b50) throw new Error('ไฟล์ Excel ไม่ถูกต้อง');
  const entries = new Map();
  let cursor = view.getUint32(end + 16, true);
  for (let i = 0; i < view.getUint16(end + 10, true); i++) {
    if (view.getUint32(cursor, true) !== 0x02014b50) throw new Error('โครงสร้างไฟล์ Excel ไม่ถูกต้อง');
    const method = view.getUint16(cursor + 10, true);
    const size = view.getUint32(cursor + 20, true);
    const nameLength = view.getUint16(cursor + 28, true);
    const name = decoder.decode(bytes.subarray(cursor + 46, cursor + 46 + nameLength));
    entries.set(name, { method, size, offset: view.getUint32(cursor + 42, true) });
    cursor += 46 + nameLength + view.getUint16(cursor + 30, true) + view.getUint16(cursor + 32, true);
  }
  async function documentAt(name) {
    const entry = entries.get(name);
    if (!entry) throw new Error('ไม่พบส่วนประกอบ Excel: ' + name);
    const start = entry.offset + 30 + view.getUint16(entry.offset + 26, true) + view.getUint16(entry.offset + 28, true);
    let body = bytes.subarray(start, start + entry.size);
    if (entry.method === 8) {
      body = new Uint8Array(await new Response(new Blob([body]).stream().pipeThrough(new DecompressionStream('deflate-raw'))).arrayBuffer());
    } else if (entry.method !== 0) throw new Error('ไม่รองรับการบีบอัดไฟล์นี้');
    const doc = new DOMParser().parseFromString(decoder.decode(body), 'application/xml');
    if (doc.getElementsByTagName('parsererror').length) throw new Error('อ่าน XML ใน Excel ไม่สำเร็จ');
    return doc;
  }
  const nodes = (root, name) => Array.from(root.getElementsByTagNameNS('*', name));
  const book = await documentAt('xl/workbook.xml');
  if (nodes(book, 'sheet').some(s => !['Data', 'Codebook', 'Readme'].includes(s.getAttribute('name')))) throw new Error('ไฟล์มีชีตเพิ่มเติม กรุณาใช้ไฟล์ที่มีเฉพาะ Data, Codebook และ Readme');
  const dataSheet = nodes(book, 'sheet').find(s => s.getAttribute('name') === 'Data');
  if (!dataSheet) throw new Error('ไม่พบชีต Data');
  const relId = dataSheet.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'id');
  const rels = await documentAt('xl/_rels/workbook.xml.rels');
  const rel = nodes(rels, 'Relationship').find(r => r.getAttribute('Id') === relId);
  if (!rel || rel.getAttribute('TargetMode') === 'External') throw new Error('ชีต Data ไม่ถูกต้อง');
  const target = rel.getAttribute('Target');
  const sheetPath = new URL(target, 'https://workbook.invalid/xl/workbook.xml').pathname.slice(1);
  let strings = [];
  if (entries.has('xl/sharedStrings.xml')) strings = nodes(await documentAt('xl/sharedStrings.xml'), 'si').map(s => nodes(s, 't').map(t => t.textContent).join(''));
  const rows = nodes(await documentAt(sheetPath), 'row').map(row => {
    const result = Array(headers.length).fill('');
    for (const cell of nodes(row, 'c')) {
      const ref = cell.getAttribute('r');
      if (!ref || !/^[A-Z]+\d+$/.test(ref)) throw new Error('ตำแหน่งเซลล์ไม่ถูกต้อง');
      let index = 0;
      for (const ch of ref.match(/^[A-Z]+/)[0]) index = index * 26 + ch.charCodeAt(0) - 64;
      index--;
      if (index >= headers.length) throw new Error('ไฟล์มีคอลัมน์เพิ่มเติม กรุณาใช้ไฟล์จากแบบฟอร์มนี้');
      if (nodes(cell, 'f').length) throw new Error('ชีต Data มีสูตร กรุณาแปลงเป็นค่าก่อนบันทึกต่อ');
      const type = cell.getAttribute('t');
      const raw = nodes(cell, 'v')[0]?.textContent ?? '';
      result[index] = type === 'inlineStr' ? nodes(cell, 't').map(t => t.textContent).join('')
        : type === 's' ? strings[Number(raw)] : (!type || type === 'n') && raw !== '' ? Number(raw) : raw;
      if (result[index] === undefined || (typeof result[index] === 'number' && !Number.isFinite(result[index]))) throw new Error('ค่าเซลล์ไม่ถูกต้อง');
    }
    return result;
  }).filter(row => row.some(value => value !== ''));
  if (!rows.length || rows[0].some((value, i) => value !== headers[i])) throw new Error('หัวคอลัมน์ไม่ตรงกับแบบฟอร์มนี้ จึงไม่เขียนทับไฟล์');
  return rows.slice(1);
}

async function selectDataFile(existing) {
  if (!window.showSaveFilePicker || !window.showOpenFilePicker) throw new Error('กรุณาเปิดด้วย Chrome หรือ Edge บนคอมพิวเตอร์เพื่อบันทึกต่อในไฟล์เดิม');
  const options = { startIn: 'desktop', types: [{ description: 'Excel workbook', accept: { 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet': ['.xlsx'] } }] };
  const handle = existing
    ? (await window.showOpenFilePicker({ ...options, multiple: false }))[0]
    : await window.showSaveFilePicker({ ...options, suggestedName: DATA_FILENAME });
  if (handle.name !== DATA_FILENAME) throw new Error('กรุณาเลือกหรือสร้างไฟล์ชื่อ ' + DATA_FILENAME);
  const rows = await readWorkbookRows(await handle.getFile(), fields.map(x => x.id));
  dataFileHandle = handle;
  return rows.length;
}
