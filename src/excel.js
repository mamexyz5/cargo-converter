import ExcelJS from 'exceljs';

export const MOPS = ['ECASH', 'GCASH', 'BBL', 'CBL', 'IBBL', 'BKASH'];
// key, default column name, source header guess, width
export const COLS = [
  ['sn', 'S/N', null, 6],
  ['date', 'Date', /^date/i, 13],
  ['days', 'DAYS', null, 10],
  ['rcp', 'RCP NO', /rece|rcp/i, 11],
  ['client', 'Name Of Client', /customer|client/i, 24],
  ['product', 'Product Name', /desc|product/i, 30],
  ['ctn', 'Ctn.NO', /ctn|carton/i, 9],
  ['oldW', 'OLD W', /net/i, 12],
  ['kgs', 'KGs W', /gross/i, 12],
  ['rate', 'Rate', /^rate/i, 10],
  ['bill', 'Bill Amount', null, 15],
  ['payment', 'Payment', null, 15],
  ['payDate', 'Date', null, 13],
  ['mop', 'MOP', null, 10],
  ['balance', 'Balance/Due', null, 16],
  ['status', 'Del. Status', null, 13],
  ['remark', 'Remark', null, 18],
];
export const MAPPABLE = ['date', 'rcp', 'client', 'product', 'ctn', 'oldW', 'kgs', 'rate'];

export const num = (v) => Number(String(v ?? '').replace(/,/g, '')) || 0;
export const bill = (r) => Math.round(num(r.rate) * num(r.oldW) * 100) / 100;
export const balance = (r) => Math.round((bill(r) - num(r.payment)) * 100) / 100;
export const days = (date, release) =>
  date && release ? Math.round((new Date(release) - new Date(date)) / 86400000) : '';

function read(cell) {
  let v = cell.value;
  if (v && typeof v === 'object' && !(v instanceof Date)) {
    if ('result' in v) v = v.result;
    else if (v.richText) v = v.richText.map((t) => t.text).join('');
    else if ('text' in v) v = v.text;
    else v = '';
  }
  if (v instanceof Date) return v.toISOString().slice(0, 10);
  if (typeof v === 'number' && /^0+$/.test(cell.numFmt || '')) return String(v).padStart(cell.numFmt.length, '0');
  if (typeof v === 'number') return String(Math.round(v * 100000) / 100000);
  return String(v ?? '').trim();
}

export function toISO(s) {
  if (!s || /^\d{4}-\d\d-\d\d$/.test(s)) return s || '';
  if (/^\d{5}$/.test(s)) return new Date((s - 25569) * 86400000).toISOString().slice(0, 10);
  const m = s.match(/^(\d{1,2})([/.-])(\d{1,2})\2(\d{4})$/);
  if (!m) return '';
  // 12/31/2026 = month first, 31-12-2026 = day first
  const [mo, d] = m[2] === '/' ? [m[1], m[3]] : [m[3], m[1]];
  return `${m[4]}-${mo.padStart(2, '0')}-${d.padStart(2, '0')}`;
}

export async function loadWorkbook(file) {
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.load(await file.arrayBuffer());
  return wb;
}

export function findHeaderRow(ws) {
  let best = 1, score = 0;
  for (let r = 1; r <= Math.min(30, ws.rowCount); r++) {
    const texts = [];
    ws.getRow(r).eachCell((c) => texts.push(read(c)));
    const s = COLS.filter((c) => c[2] && texts.some((t) => c[2].test(t))).length;
    if (s > score) [best, score] = [r, s];
  }
  return best;
}

export function readSheet(ws, headerRow) {
  const headers = [];
  for (let i = 1; i <= ws.columnCount; i++) {
    headers.push({ i, letter: ws.getColumn(i).letter, name: read(ws.getRow(headerRow).getCell(i)).replace(/\s+/g, ' ') });
  }
  const data = [];
  for (let r = headerRow + 1; r <= ws.rowCount; r++) {
    const row = {};
    headers.forEach((h) => (row[h.i] = read(ws.getRow(r).getCell(h.i))));
    data.push(row);
  }
  return { headers, data };
}

export const guessMap = (headers) =>
  Object.fromEntries(COLS.filter((c) => MAPPABLE.includes(c[0])).map(([k, , re]) => [k, re ? headers.find((h) => re.test(h.name))?.i || '' : '']));

export function buildRows(data, map, defaultRate) {
  return data
    .filter((row) => !Object.values(row).some((v) => /container stock|^(grand |sub )?total\s*:?$/i.test(v)))
    .filter((row) => row[map.client] || row[map.product])
    .map((row) => {
      const r = { payment: '', payDate: '', mop: '', status: '', remark: '' };
      MAPPABLE.forEach((k) => (r[k] = row[map[k]] || ''));
      r.date = toISO(r.date) || r.date;
      r.rate = r.rate || defaultRate;
      return r;
    });
}

export async function exportExcel(rows, labels, meta) {
  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet(meta.shipment || 'Shipment', {
    views: [{ state: 'frozen', ySplit: 4 }],
    pageSetup: { orientation: 'landscape', fitToPage: true, fitToWidth: 1, fitToHeight: 0, paperSize: 9 },
  });
  COLS.forEach((c, i) => (ws.getColumn(i + 1).width = c[3]));
  ws.mergeCells('A1:Q1');
  ws.getCell('A1').value = meta.company;
  ws.getCell('A1').font = { bold: true, size: 18, color: { argb: 'FF008A3E' } };
  ws.getCell('A1').alignment = { horizontal: 'center' };
  ws.getRow(2).values = ['Shipment Number', '', meta.shipment, '', 'BL CTN', num(meta.blCtn), 'TOTAL CTN'];
  ws.getCell('J2').value = 'Release Date';
  ws.getCell('L2').value = meta.release ? new Date(meta.release) : '';
  ws.getCell('L2').numFmt = 'dd-mm-yyyy';
  ws.getRow(4).values = COLS.map((c) => labels[c[0]]);

  const col = (k) => ws.getColumn(COLS.findIndex((c) => c[0] === k) + 1).letter;
  const first = 5, last = first + rows.length - 1;
  rows.forEach((r, i) => {
    const n = first + i;
    const date = toISO(r.date), pd = toISO(r.payDate);
    const values = {
      ...r,
      sn: i + 1,
      date: date ? new Date(date) : r.date,
      payDate: pd ? new Date(pd) : '',
      days: date && meta.release ? { formula: `$L$2-${col('date')}${n}`, result: days(date, meta.release) } : '',
      ctn: r.ctn === '' ? '' : num(r.ctn),
      oldW: num(r.oldW),
      kgs: r.kgs === '' ? '' : num(r.kgs),
      rate: num(r.rate),
      payment: r.payment === '' ? '' : num(r.payment),
      bill: { formula: `${col('rate')}${n}*${col('oldW')}${n}`, result: bill(r) },
      balance: { formula: `${col('bill')}${n}-${col('payment')}${n}`, result: balance(r) },
    };
    ws.getRow(n).values = COLS.map((c) => values[c[0]]);
    ws.getCell(`${col('mop')}${n}`).dataValidation = { type: 'list', allowBlank: true, formulae: [`"${MOPS.join(',')}"`] };
  });

  const total = last + 1;
  ws.getCell(`${col('product')}${total}`).value = 'Total';
  const sum = (k, f) => ({ formula: `SUM(${col(k)}${first}:${col(k)}${last})`, result: rows.reduce((a, r) => a + f(r), 0) });
  [['ctn'], ['oldW'], ['kgs'], ['bill', bill], ['payment'], ['balance', balance]].forEach(([k, f]) => {
    ws.getCell(`${col(k)}${total}`).value = sum(k, f || ((r) => num(r[k])));
  });
  ws.getCell('H2').value = { formula: `${col('ctn')}${total}`, result: rows.reduce((a, r) => a + num(r.ctn), 0) };

  const thin = { style: 'thin' };
  for (let n = 4; n <= total; n++) {
    COLS.forEach(([k], i) => {
      const c = ws.getRow(n).getCell(i + 1);
      c.border = { top: thin, left: thin, bottom: thin, right: thin };
      c.alignment = { vertical: 'middle', wrapText: true };
      if (n === 4 || n === total) {
        c.font = { bold: true };
        c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: n === 4 ? 'FFE2EFDA' : 'FFFFFF00' } };
      }
      if (n > 4 && ['date', 'payDate'].includes(k)) c.numFmt = 'dd-mm-yyyy';
      if (n > 4 && ['bill', 'payment', 'balance'].includes(k)) c.numFmt = '#,##0.##;(#,##0.##)';
      if (n > 4 && ['oldW', 'kgs', 'rate'].includes(k)) c.numFmt = '#,##0.00';
      if (n > 4 && k === 'days') c.numFmt = '0 "Days"';
    });
  }

  const url = URL.createObjectURL(new Blob([await wb.xlsx.writeBuffer()]));
  const a = Object.assign(document.createElement('a'), { href: url, download: `${meta.shipment || 'shipment'}.xlsx` });
  a.click();
  setTimeout(() => URL.revokeObjectURL(url), 1000);
}
