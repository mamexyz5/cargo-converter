import { useEffect, useState } from 'react';
import { COLS, MAPPABLE, MOPS, num, bill, balance, days, toISO, evaluateFormula, loadWorkbook, findHeaderRow, readSheet, guessMap, buildRows, exportExcel } from './excel.js';

const KEY = 'cargo-converter';
const saved = (() => { try { return JSON.parse(localStorage.getItem(KEY)) || {}; } catch { return {}; } })();
const defaults = Object.fromEntries(COLS.map((c) => [c[0], c[1]]));
const META_DEFAULTS = {
  company: 'Green Carao',
  shipment: '',
  blCtn: '',
  release: '',
  rate: '250',
  vesselRelease: '',
  loadingDate: '',
  bolNumber: '',
  cbm: '',
  lcNumber: '',
  lcDate: '',
};
const LEFT_INPUTS = [
  ['lcAmount', 'Total LC Amount ($)'],
  ['lcCommission', 'LC COMMISSION'],
  ['lcInsurance', 'LC INSURANCE'],
  ['lcDocFee', 'LC DOC PROC FEE'],
  ['containerUsd', 'Container Cost ($)'],
  ['containerLocal', 'Local'],
  ['chinaRmb', 'Other China Cost (RMB)'],
  ['chinaLocal', 'Local'],
  ['lcValue', 'LC VALUE ($)'],
];
const SHIPMENT_COSTS = [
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
const SUMMARY_DEFAULTS = {
  lcAmount: '', lcCommission: '', lcInsurance: '', lcDocFee: '',
  containerUsd: '', containerLocal: '', chinaRmb: '', chinaLocal: '', lcValue: '',
  ...Object.fromEntries(SHIPMENT_COSTS.map(([key]) => [key, ''])),
};
const fmt = (n) => n.toLocaleString('en-US', { maximumFractionDigits: 2 });
const idOf = (r) => [r.rcp, r.client, r.product, r.date].join('|');

export default function App() {
  const [meta, setMeta] = useState({ ...META_DEFAULTS, ...saved.meta });
  const [labels, setLabels] = useState(saved.labels || defaults);
  const [rows, setRows] = useState(saved.rows || []);
  const [summaryValues, setSummaryValues] = useState({ ...SUMMARY_DEFAULTS, ...saved.summaryValues });
  const [summaryStyles, setSummaryStyles] = useState(saved.summaryStyles || {});
  const [activeSummaryCell, setActiveSummaryCell] = useState('');
  const [wb, setWb] = useState(null);
  const [sheet, setSheet] = useState('');
  const [headerRow, setHeaderRow] = useState(1);
  const [map, setMap] = useState({});
  const [error, setError] = useState('');

  useEffect(() => {
    try { localStorage.setItem(KEY, JSON.stringify({ meta, labels, rows, summaryValues, summaryStyles })); }
    catch { setError('Auto-save kora jacche na. Excel download kore rakhun.'); }
  }, [meta, labels, rows, summaryValues, summaryStyles]);

  const src = wb && sheet ? readSheet(wb.getWorksheet(sheet), headerRow) : null;

  function pickSheet(book, name) {
    const hr = findHeaderRow(book.getWorksheet(name));
    setSheet(name);
    setHeaderRow(hr);
    setMap(guessMap(readSheet(book.getWorksheet(name), hr).headers));
  }

  async function upload(e) {
    const file = e.target.files[0];
    e.target.value = '';
    if (!file) return;
    try {
      const book = await loadWorkbook(file);
      setWb(book);
      pickSheet(book, book.worksheets[0].name);
      setError('');
    } catch {
      setError('File porte parini. Excel theke .xlsx hishebe Save As kore abar upload korun.');
    }
  }

  function generate() {
    const next = buildRows(src.data, map, meta.rate);
    if (!next.length) return setError('Kono row pawa jayni. Header row ar column match check korun.');
    const manual = rows.filter((r) => r.payment || r.mop || r.payDate || r.status || r.remark);
    // keep hand-typed values for rows that appear again
    const merged = next.map((r) => {
      const i = manual.findIndex((o) => idOf(o) === idOf(r));
      if (i < 0) return r;
      const [o] = manual.splice(i, 1);
      return { ...r, payment: o.payment, payDate: o.payDate, mop: o.mop, status: o.status, remark: o.remark };
    });
    if (manual.length && !confirm(`${manual.length} ta row-er hate lekha data muche jabe. Continue?`)) return;
    setRows(merged);
    setError('');
  }

  const edit = (i, k, v) => setRows(rows.map((r, j) => (j === i ? { ...r, [k]: v } : r)));
  const sumValue = (f) => rows.reduce((a, r) => a + f(r), 0);
  const sum = (f) => fmt(sumValue(f));
  const totals = { ctn: sum((r) => num(r.ctn)), oldW: sum((r) => num(r.oldW)), kgs: sum((r) => num(r.kgs)), bill: sum(bill), payment: sum((r) => num(r.payment)), balance: sum(balance) };
  const amountTotal = (f) => Math.round(sumValue(f) * 100) / 100;
  const saleTotal = amountTotal(bill);
  const receivedTotal = amountTotal((r) => num(r.payment));
  const dueTotal = Math.round((saleTotal - receivedTotal) * 100) / 100;
  const displayAmount = (n) => n < 0 ? `(${fmt(-n)})` : fmt(n);
  const lcDate = toISO(meta.lcDate).split('-').reverse().join('-');
  const summaryNumber = (key) => evaluateFormula(summaryValues[key]);
  const lcCostResults = ['lcCommission', 'lcInsurance', 'lcDocFee'].map(summaryNumber);
  const shipmentCostResults = SHIPMENT_COSTS.map(([key]) => summaryNumber(key));
  const lcCostTotal = lcCostResults.every((r) => r.valid) ? lcCostResults.reduce((total, r) => total + r.value, 0) : null;
  const shipmentCostTotal = shipmentCostResults.every((r) => r.valid) ? shipmentCostResults.reduce((total, r) => total + r.value, 0) : null;
  const netProfit = shipmentCostTotal === null ? null : saleTotal - shipmentCostTotal;
  const shownAmount = (result) => result.valid ? fmt(result.value) : '#VALUE!';

  function summaryInput(key, id) {
    const result = summaryNumber(key);
    return (
      <input
        className={`summary-input${result.valid ? '' : ' formula-error'}`}
        aria-label={key}
        aria-invalid={!result.valid}
        title={result.valid ? 'Number ba formula, jemon =SUM(10,20)' : 'Formula thik noy'}
        value={summaryValues[key] ?? ''}
        onFocus={() => setActiveSummaryCell(id)}
        onChange={(e) => setSummaryValues({ ...summaryValues, [key]: e.target.value })}
        style={summaryStyles[id] || {}}
      />
    );
  }

  function styleActive(styleKey, value) {
    if (!activeSummaryCell) return;
    setSummaryStyles((current) => ({
      ...current,
      [activeSummaryCell]: { ...current[activeSummaryCell], [styleKey]: value },
    }));
  }

  function downloadExcel() {
    if (Object.keys(summaryValues).some((key) => !summaryNumber(key).valid)) {
      setError('Summary-r formula thik korun. Invalid value thakle Excel download hobe na.');
      return;
    }
    exportExcel(rows, labels, meta, summaryValues, summaryStyles)
      .then(() => setError(''))
      .catch(() => setError('Excel toiri hoyni. Abar try korun.'));
  }

  function cell(r, i, k) {
    const formatId = `data-${i}-${k}`;
    const formatted = (content, className = '') => <span tabIndex="0" className={`format-cell ${className}`} onFocus={() => setActiveSummaryCell(formatId)} onClick={() => setActiveSummaryCell(formatId)} style={summaryStyles[formatId] || {}}>{content}</span>;
    if (k === 'sn') return formatted(i + 1);
    if (k === 'days') return formatted(days(toISO(r.date), meta.release));
    if (k === 'bill') return formatted(fmt(bill(r)));
    if (k === 'balance') return formatted(fmt(balance(r)), balance(r) < 0 ? 'neg' : '');
    const props = { value: r[k], 'aria-label': `${labels[k]} ${i + 1}`, onChange: (e) => edit(i, k, e.target.value), onFocus: () => setActiveSummaryCell(formatId), className: k, style: summaryStyles[formatId] || {} };
    if (k === 'mop') return <select {...props}><option value="">Select</option>{MOPS.map((m) => <option key={m}>{m}</option>)}</select>;
    if (k === 'payDate' || (k === 'date' && (!r.date || toISO(r.date)))) return <input type="date" {...props} />;
    return <input {...props} inputMode={['payment', 'rate', 'oldW', 'kgs', 'ctn'].includes(k) ? 'decimal' : 'text'} />;
  }

  const field = (k, label, type = 'text') => (
    <label key={k}>{label}<input type={type} step={type === 'number' ? 'any' : undefined} value={meta[k] ?? ''} onChange={(e) => setMeta({ ...meta, [k]: e.target.value })} /></label>
  );

  return (
    <main>
      <header>
        <h1>Cargo Sheet Converter</h1>
        <label className="upload">Upload packing list (.xlsx)<input type="file" accept=".xlsx" onChange={upload} /></label>
      </header>
      {error && <p className="error" role="alert">{error}</p>}

      <section>
        <h2>Shipment details</h2>
        <div className="fields">
          {field('company', 'Company')}
          {field('shipment', 'Shipment number')}
          {field('blCtn', 'BL CTN', 'number')}
          {field('release', 'Container release date', 'date')}
          {field('vesselRelease', 'Vessel release date', 'date')}
          {field('loadingDate', 'Loading date', 'date')}
          {field('bolNumber', 'Bill of lading number')}
          {field('cbm', 'Total CBM', 'number')}
          {field('rate', 'Default rate', 'number')}
        </div>
      </section>

      <section>
        <h2>LC details</h2>
        <div className="fields">
          {field('lcNumber', 'LC number')}
          {field('lcDate', 'LC date', 'date')}
        </div>
      </section>

      {src && (
        <section>
          <h2>Column match korun</h2>
          <div className="fields">
            <label>Sheet<select value={sheet} onChange={(e) => pickSheet(wb, e.target.value)}>{wb.worksheets.map((w) => <option key={w.name}>{w.name}</option>)}</select></label>
            <label>Header row<input type="number" min="1" value={headerRow} onChange={(e) => setHeaderRow(Math.max(1, +e.target.value))} /></label>
            {MAPPABLE.map((k) => (
              <label key={k}>{labels[k]}
                <select value={map[k] || ''} onChange={(e) => setMap({ ...map, [k]: +e.target.value || '' })}>
                  <option value="">(khali)</option>
                  {src.headers.map((h) => <option key={h.i} value={h.i}>{h.letter}: {h.name || 'no name'}</option>)}
                </select>
              </label>
            ))}
          </div>
          <button onClick={generate}>Table toiri korun</button>
        </section>
      )}

      <details>
        <summary>Column name change korun</summary>
        <div className="fields">
          {COLS.map(([k, name]) => (
            <label key={k}>{name}{k === 'payDate' ? ' (payment)' : ''}<input value={labels[k]} onChange={(e) => setLabels({ ...labels, [k]: e.target.value })} /></label>
          ))}
        </div>
        <button onClick={() => setLabels(defaults)}>Default name-e firiye nin</button>
      </details>

      {rows.length > 0 && (
        <>
          <div className="bar">
            <span>Bill {totals.bill}</span><span>Received {totals.payment}</span><span>Due {totals.balance}</span>
            <button onClick={downloadExcel}>Download Excel</button>
          </div>
          <div className="scroll">
            <table>
              <thead><tr>{COLS.map(([k]) => <th key={k}>{labels[k]}</th>)}</tr></thead>
              <tbody>{rows.map((r, i) => <tr key={i}>{COLS.map(([k]) => <td key={k}>{cell(r, i, k)}</td>)}</tr>)}</tbody>
              <tfoot><tr>{COLS.map(([k]) => <td key={k}>{k === 'product' ? 'Total' : totals[k]}</td>)}</tr></tfoot>
            </table>
          </div>
          <div className="summary-tools" role="toolbar" aria-label="Preview formatting">
            <span>{activeSummaryCell ? 'Selected value' : 'Value select korun'}</span>
            <button type="button" aria-label="Bold" aria-pressed={!!summaryStyles[activeSummaryCell]?.fontWeight} onClick={() => styleActive('fontWeight', summaryStyles[activeSummaryCell]?.fontWeight ? '' : 'bold')}><b>B</b></button>
            <button type="button" aria-label="Italic" aria-pressed={!!summaryStyles[activeSummaryCell]?.fontStyle} onClick={() => styleActive('fontStyle', summaryStyles[activeSummaryCell]?.fontStyle ? '' : 'italic')}><i>I</i></button>
            <button type="button" aria-label="Underline" aria-pressed={!!summaryStyles[activeSummaryCell]?.textDecoration} onClick={() => styleActive('textDecoration', summaryStyles[activeSummaryCell]?.textDecoration ? '' : 'underline')}><u>U</u></button>
            <label>Text color<input aria-label="Text color" type="color" onChange={(e) => styleActive('color', e.target.value)} /></label>
            <label>Cell color<input aria-label="Cell color" type="color" onChange={(e) => styleActive('backgroundColor', e.target.value)} /></label>
            <label>Size<select aria-label="Font size" defaultValue="12px" onChange={(e) => styleActive('fontSize', e.target.value)}><option value="10px">10</option><option value="12px">12</option><option value="14px">14</option><option value="16px">16</option><option value="18px">18</option></select></label>
          </div>
          <div className="summary-preview">
            <table className="summary-table summary-left">
              <tbody>
                <tr><th colSpan="3">Bill Of Lading Weight</th><td>{fmt(sumValue((r) => num(r.oldW)))}</td></tr>
                <tr><th colSpan="3">Total CBM</th><td>{meta.cbm ? fmt(num(meta.cbm)) : ''}</td></tr>
                <tr><th colSpan="3">Total BL CTN</th><td>{meta.blCtn ? fmt(num(meta.blCtn)) : ''}</td></tr>
                <tr><th colSpan="3">TOTAL CTN</th><td>{fmt(sumValue((r) => num(r.ctn)))}</td></tr>
                {LEFT_INPUTS.slice(0, 4).map(([key, label]) => <tr key={key}><th colSpan="3">{label}</th><td className="summary-edit-cell">{summaryInput(key, `left-${key}`)}</td></tr>)}
                <tr className="summary-highlight"><th colSpan="3">TOTAL LC COST</th><td>{lcCostTotal === null ? '#VALUE!' : fmt(lcCostTotal)}</td></tr>
                <tr><th>{LEFT_INPUTS[4][1]}</th><td className="summary-edit-cell">{summaryInput('containerUsd', 'left-containerUsd')}</td><th>{LEFT_INPUTS[5][1]}</th><td className="summary-edit-cell">{summaryInput('containerLocal', 'left-containerLocal')}</td></tr>
                <tr><th>{LEFT_INPUTS[6][1]}</th><td className="summary-edit-cell">{summaryInput('chinaRmb', 'left-chinaRmb')}</td><th>{LEFT_INPUTS[7][1]}</th><td className="summary-edit-cell">{summaryInput('chinaLocal', 'left-chinaLocal')}</td></tr>
                <tr><th colSpan="3">LC NO-{meta.lcNumber} Date: {lcDate}</th><td /></tr>
                <tr><th colSpan="3">{LEFT_INPUTS[8][1]}</th><td className="summary-edit-cell">{summaryInput('lcValue', 'left-lcValue')}</td></tr>
              </tbody>
            </table>
            <table className="summary-table summary-right">
              <thead><tr className="summary-heading"><th colSpan="2">Shipment Tax</th></tr></thead>
              <tbody>
                {SHIPMENT_COSTS.map(([key, label]) => <tr key={key}><th>{label}</th><td className="summary-edit-cell">{summaryInput(key, `right-${key}`)}</td></tr>)}
                <tr className="summary-highlight"><th>Total Cost</th><td>{shipmentCostTotal === null ? '#VALUE!' : fmt(shipmentCostTotal)}</td></tr>
                <tr className="summary-sale"><th>TOTAL SALE</th><td>{displayAmount(saleTotal)}</td></tr>
                <tr><th>TOTAL RECEIVED</th><td>{displayAmount(receivedTotal)}</td></tr>
                <tr className="summary-highlight"><th>TOTAL DUE</th><td>{displayAmount(dueTotal)}</td></tr>
                <tr className="summary-sale"><th>NET PROFIT</th><td>{netProfit === null ? '#VALUE!' : displayAmount(netProfit)}</td></tr>
              </tbody>
            </table>
          </div>
        </>
      )}
    </main>
  );
}
