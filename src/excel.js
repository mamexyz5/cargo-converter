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
export function evaluateFormula(input) {
  const source = String(input ?? '').trim();
  if (!source) return { valid: true, value: 0 };
  if (!source.startsWith('=')) {
    const value = Number(source.replace(/,/g, ''));
    return Number.isFinite(value) ? { valid: true, value } : { valid: false, value: 0 };
  }

  const expression = source.slice(1);
  const tokens = [];
  let position = 0;
  const tokenPattern = /\s*(SUM|(?:\d+\.?\d*|\.\d+)|[()+\-*/,])/iy;
  while (position < expression.length) {
    tokenPattern.lastIndex = position;
    const match = tokenPattern.exec(expression);
    if (!match) return { valid: false, value: 0 };
    tokens.push(match[1].toUpperCase());
    position = tokenPattern.lastIndex;
  }

  let cursor = 0;
  const parsePrimary = () => {
    const token = tokens[cursor++];
    if (token === '+' || token === '-') {
      const value = parsePrimary();
      return token === '-' ? -value : value;
    }
    if (token === '(') {
      const value = parseExpression();
      if (tokens[cursor++] !== ')') throw new Error('Unclosed group');
      return value;
    }
    if (token === 'SUM') {
      if (tokens[cursor++] !== '(') throw new Error('SUM requires parentheses');
      let total = parseExpression();
      while (tokens[cursor] === ',') {
        cursor++;
        total += parseExpression();
      }
      if (tokens[cursor++] !== ')') throw new Error('Unclosed SUM');
      return total;
    }
    if (token === undefined || !/^(?:\d+\.?\d*|\.\d+)$/.test(token)) throw new Error('Expected a number');
    return Number(token);
  };
  const parseTerm = () => {
    let value = parsePrimary();
    while (tokens[cursor] === '*' || tokens[cursor] === '/') {
      const operator = tokens[cursor++];
      const next = parsePrimary();
      if (operator === '/' && next === 0) throw new Error('Division by zero');
      value = operator === '*' ? value * next : value / next;
    }
    return value;
  };
  function parseExpression() {
    let value = parseTerm();
    while (tokens[cursor] === '+' || tokens[cursor] === '-') {
      const operator = tokens[cursor++];
      const next = parseTerm();
      value = operator === '+' ? value + next : value - next;
    }
    return value;
  }

  try {
    const value = parseExpression();
    if (cursor !== tokens.length || !Number.isFinite(value)) return { valid: false, value: 0 };
    return { valid: true, value };
  } catch {
    return { valid: false, value: 0 };
  }
}
export const bill = (r) => Math.round(num(r.rate) * num(r.oldW) * 100) / 100;
export const balance = (r) => Math.round((bill(r) - num(r.payment)) * 100) / 100;
export const days = (date, release) =>
  date && release ? Math.round((new Date(release) - new Date(date)) / 86400000) : '';

const amountFormat = (value) => {
  const rounded = Math.round(Number(value) * 100) / 100;
  return Number.isInteger(rounded) ? '#,##0;(#,##0)' : '#,##0.##;(#,##0.##)';
};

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

export async function exportExcel(rows, labels, meta, summaryValues = {}, summaryStyles = {}) {
  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet(meta.shipment || 'Shipment', {
    views: [{ state: 'frozen', ySplit: 4 }],
    pageSetup: { orientation: 'landscape', fitToPage: true, fitToWidth: 1, fitToHeight: 0, paperSize: 9 },
  });
  COLS.forEach((c, i) => (ws.getColumn(i + 1).width = c[3]));
  const merged = (range, value) => {
    ws.mergeCells(range);
    const cell = ws.getCell(range.split(':')[0]);
    cell.value = value;
    return cell;
  };
  const dateCell = (cell, value) => {
    const date = toISO(value);
    cell.value = date ? new Date(date) : '';
    cell.numFmt = 'dd-mm-yyyy';
    return cell;
  };

  merged('A1:C1', 'Vessel Release Date:').font = { bold: true, italic: true };
  dateCell(merged('D1:F1', ''), meta.vesselRelease);
  merged('G1:O1', meta.company || 'Green Carao');
  ws.getCell('P1').value = 'Loading Date:';
  dateCell(ws.getCell('Q1'), meta.loadingDate);
  merged('G2:O2', 'Service First');
  merged('P2:Q2', 'BILL OF LADING NUMBER:');
  merged('A3:B3', 'Shipment Number');
  merged('C3:D3', meta.shipment);
  merged('E3:F3', 'BL CTN');
  ws.getCell('G3').value = num(meta.blCtn);
  merged('H3:I3', 'TOTAL CTN-');
  ws.getCell('J3').value = '';
  merged('K3:L3', 'Container Release Date:');
  dateCell(merged('M3:O3', ''), meta.release);
  merged('P3:Q3', meta.bolNumber);
  merged('A2:F2', '');
  ws.getRow(4).values = COLS.map((c) => labels[c[0]]);

  ws.getRow(1).height = 23;
  ws.getRow(2).height = 21;
  ws.getRow(3).height = 24;
  ws.getCell('G1').font = { bold: true, italic: true, size: 18, color: { argb: 'FF008A3E' } };
  ws.getCell('G1').alignment = { horizontal: 'center', vertical: 'middle' };
  ws.getCell('G2').font = { bold: true, italic: true, color: { argb: 'FFFF0000' } };
  ws.getCell('G2').alignment = { horizontal: 'center', vertical: 'middle' };
  ['A1', 'P1', 'P2', 'A3', 'E3', 'H3', 'K3'].forEach((address) => {
    ws.getCell(address).font = { bold: true, italic: true };
    ws.getCell(address).alignment = { vertical: 'middle', wrapText: true };
  });
  ['D1', 'Q1', 'C3', 'G3', 'J3', 'M3', 'P3'].forEach((address) => {
    ws.getCell(address).font = { bold: true };
    ws.getCell(address).alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
  });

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
  const ctnTotal = rows.reduce((a, r) => a + num(r.ctn), 0);
  const billTotal = Math.round(rows.reduce((a, r) => a + bill(r), 0) * 100) / 100;
  const paymentTotal = Math.round(rows.reduce((a, r) => a + num(r.payment), 0) * 100) / 100;
  ws.getCell('J3').value = { formula: `${col('ctn')}${total}`, result: ctnTotal };
  ws.getCell('G3').numFmt = '#,##0';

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
      if (n > 4 && ['bill', 'balance'].includes(k)) c.numFmt = amountFormat(c.value.result);
      if (n > 4 && k === 'payment') c.numFmt = '#,##0.##;(#,##0.##)';
      if (n > 4 && ['oldW', 'kgs', 'rate'].includes(k)) c.numFmt = '#,##0.00';
      if (n > 4 && k === 'days') c.numFmt = '0 "Days"';
    });
  }

  const footerStart = total + 1;
  const setLeftRow = (row, label, value, format = amountFormat(value?.result ?? value)) => {
    merged(`A${row}:E${row}`, label);
    const cell = ws.getCell(`F${row}`);
    cell.value = value;
    cell.numFmt = format;
    return cell;
  };
  const setRightRow = (row, label, value, format = amountFormat(value?.result ?? value)) => {
    merged(`I${row}:J${row}`, label);
    const cell = ws.getCell(`K${row}`);
    cell.value = value;
    cell.numFmt = format;
    return cell;
  };
  const oldWeight = Math.round(rows.reduce((a, r) => a + num(r.oldW), 0) * 100) / 100;

  const summaryValue = (key) => {
    const result = evaluateFormula(summaryValues[key]);
    return result.valid ? result.value : '';
  };
  setLeftRow(footerStart, 'Bill Of Lading Weight', oldWeight, '#,##0.00');
  setLeftRow(footerStart + 1, 'Total CBM', num(meta.cbm), '#,##0.00');
  setLeftRow(footerStart + 2, 'Total BL CTN', num(meta.blCtn), '#,##0.00');
  setLeftRow(footerStart + 3, 'TOTAL CTN', { formula: `${col('ctn')}${total}`, result: ctnTotal }, '#,##0');
  setLeftRow(footerStart + 4, 'Total LC Amount ($)', summaryValue('lcAmount'));
  setLeftRow(footerStart + 5, 'LC COMMISSION', summaryValue('lcCommission'));
  setLeftRow(footerStart + 6, 'LC INSURANCE', summaryValue('lcInsurance'));
  setLeftRow(footerStart + 7, 'LC DOC PROC FEE', summaryValue('lcDocFee'));
  setLeftRow(footerStart + 8, 'TOTAL LC COST', {
    formula: `SUM(F${footerStart + 5}:F${footerStart + 7})`,
    result: ['lcCommission', 'lcInsurance', 'lcDocFee'].reduce((sum, key) => sum + summaryValue(key), 0),
  });

  const costInputs = [
    ['cnf', 'CNF & Others'],
    ['transport', 'Transport Cost'],
    ['labour', 'Labour Bill & Other'],
    ['container', 'Container Cost'],
    ['china', 'Other China Cost'],
    ['commission', 'LC COMMISSION'],
    ['insurance', 'LC INSURANCE'],
    ['doc', 'LC DOC COST'],
    ['warehouse', 'warehouse + load'],
  ];
  merged(`I${footerStart}:K${footerStart}`, 'Shipment Tax');
  const costRows = costInputs.map(([key, label], index) => {
    const row = footerStart + index + 1;
    setRightRow(row, label, summaryValue(key));
    return row;
  });
  const totalCostRow = footerStart + costInputs.length + 1;
  const saleRow = totalCostRow + 1;
  const receivedRow = saleRow + 1;
  const dueRow = receivedRow + 1;
  const profitRow = dueRow + 1;
  const costTotal = costInputs.reduce((sum, [key]) => sum + summaryValue(key), 0);
  setRightRow(totalCostRow, 'Total Cost', {
    formula: `SUM(K${costRows[0]}:K${costRows[costRows.length - 1]})`,
    result: costTotal,
  });
  setRightRow(saleRow, 'TOTAL SALE', { formula: `${col('bill')}${total}`, result: billTotal });
  setRightRow(receivedRow, 'TOTAL RECEIVED', { formula: `${col('payment')}${total}`, result: paymentTotal });
  setRightRow(dueRow, 'TOTAL DUE', { formula: `K${saleRow}-K${receivedRow}`, result: Math.round((billTotal - paymentTotal) * 100) / 100 });
  setRightRow(profitRow, 'NET PROFIT', { formula: `K${saleRow}-K${totalCostRow}`, result: billTotal - costTotal });

  const setNoteRow = (row, label, unitLabel) => {
    merged(`A${row}:C${row}`, label);
    ws.getCell(`D${row}`).value = '';
    ws.getCell(`D${row}`).numFmt = '#,##0.00';
    ws.getCell(`E${row}`).value = unitLabel;
    ws.getCell(`E${row}`).font = { bold: true };
    ws.getCell(`F${row}`).value = '';
    ws.getCell(`F${row}`).numFmt = '#,##0.00';
  };
  setNoteRow(footerStart + 9, 'Container Cost ($)', 'Local');
  ws.getCell(`D${footerStart + 9}`).value = summaryValue('containerUsd');
  ws.getCell(`F${footerStart + 9}`).value = summaryValue('containerLocal');
  setNoteRow(footerStart + 10, 'Other China Cost (RMB)', 'Local');
  ws.getCell(`D${footerStart + 10}`).value = summaryValue('chinaRmb');
  ws.getCell(`F${footerStart + 10}`).value = summaryValue('chinaLocal');
  merged(`A${footerStart + 11}:C${footerStart + 11}`, `LC NO-${meta.lcNumber || ''}`);
  ws.getCell(`D${footerStart + 11}`).value = 'Date:';
  dateCell(ws.getCell(`E${footerStart + 11}`), meta.lcDate);
  setLeftRow(footerStart + 12, 'LC VALUE ($)', summaryValue('lcValue'));

  const footerEnd = Math.max(footerStart + 12, profitRow);
  const styleFooter = (row, start, end) => {
    for (let column = start; column <= end; column++) {
      const cell = ws.getRow(row).getCell(column);
      cell.border = { top: thin, left: thin, bottom: thin, right: thin };
      cell.alignment = { vertical: 'middle', wrapText: true };
    }
  };
  for (let row = footerStart; row <= footerEnd; row++) {
    styleFooter(row, 1, 6);
    styleFooter(row, 9, 11);
    for (let column = 1; column <= 6; column++) ws.getRow(row).getCell(column).font = { ...ws.getRow(row).getCell(column).font, size: 10 };
    for (let column = 9; column <= 11; column++) ws.getRow(row).getCell(column).font = { ...ws.getRow(row).getCell(column).font, size: 10 };
  }
  for (let column = 9; column <= 11; column++) {
    ws.getRow(footerStart).getCell(column).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFE2EFDA' } };
    ws.getRow(footerStart).getCell(column).font = { bold: true };
  }
  [[footerStart + 8, 1, 6], [totalCostRow, 9, 11], [dueRow, 9, 11]].forEach(([row, start, end]) => {
    for (let column = start; column <= end; column++) {
      ws.getRow(row).getCell(column).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFFFF00' } };
      ws.getRow(row).getCell(column).font = { bold: true };
    }
  });
  [saleRow, profitRow].forEach((row) => {
    for (let column = 9; column <= 11; column++) {
      ws.getRow(row).getCell(column).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF00B050' } };
      ws.getRow(row).getCell(column).font = { bold: true, color: { argb: 'FFFFFFFF' } };
    }
  });
  const summaryCells = {
    'left-lcAmount': `F${footerStart + 4}`,
    'left-lcCommission': `F${footerStart + 5}`,
    'left-lcInsurance': `F${footerStart + 6}`,
    'left-lcDocFee': `F${footerStart + 7}`,
    'left-containerUsd': `D${footerStart + 9}`,
    'left-containerLocal': `F${footerStart + 9}`,
    'left-chinaRmb': `D${footerStart + 10}`,
    'left-chinaLocal': `F${footerStart + 10}`,
    'left-lcValue': `F${footerStart + 12}`,
  };
  costInputs.forEach(([key], index) => {
    summaryCells[`right-${key}`] = `K${footerStart + index + 1}`;
  });
  Object.entries(summaryStyles).forEach(([id, style]) => {
    let address = summaryCells[id];
    const dataMatch = /^data-(\d+)-(.+)$/.exec(id);
    if (dataMatch) {
      const column = COLS.findIndex(([key]) => key === dataMatch[2]) + 1;
      if (column > 0) address = `${ws.getColumn(column).letter}${first + Number(dataMatch[1])}`;
    }
    const cell = address && ws.getCell(address);
    if (!cell) return;
    cell.font = {
      ...cell.font,
      ...(style.fontWeight ? { bold: style.fontWeight === 'bold' } : {}),
      ...(style.fontStyle ? { italic: style.fontStyle === 'italic' } : {}),
      ...(style.textDecoration ? { underline: style.textDecoration === 'underline' } : {}),
      ...(style.fontSize ? { size: parseInt(style.fontSize, 10) } : {}),
      ...(style.color ? { color: { argb: `FF${style.color.slice(1).toUpperCase()}` } } : {}),
    };
    if (style.backgroundColor) {
      cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: `FF${style.backgroundColor.slice(1).toUpperCase()}` } };
    }
  });
  ws.pageSetup.printArea = `A1:Q${footerEnd}`;

  const url = URL.createObjectURL(new Blob([await wb.xlsx.writeBuffer()]));
  const a = Object.assign(document.createElement('a'), { href: url, download: `${meta.shipment || 'shipment'}.xlsx` });
  a.click();
  setTimeout(() => URL.revokeObjectURL(url), 1000);
}
