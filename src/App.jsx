import { useEffect, useState } from 'react';
import { COLS, MAPPABLE, MOPS, num, bill, balance, days, toISO, loadWorkbook, findHeaderRow, readSheet, guessMap, buildRows, exportExcel } from './excel.js';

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
const fmt = (n) => n.toLocaleString('en-US', { maximumFractionDigits: 2 });
const idOf = (r) => [r.rcp, r.client, r.product, r.date].join('|');

export default function App() {
  const [meta, setMeta] = useState({ ...META_DEFAULTS, ...saved.meta });
  const [labels, setLabels] = useState(saved.labels || defaults);
  const [rows, setRows] = useState(saved.rows || []);
  const [wb, setWb] = useState(null);
  const [sheet, setSheet] = useState('');
  const [headerRow, setHeaderRow] = useState(1);
  const [map, setMap] = useState({});
  const [error, setError] = useState('');

  useEffect(() => {
    try { localStorage.setItem(KEY, JSON.stringify({ meta, labels, rows })); }
    catch { setError('Auto-save kora jacche na. Excel download kore rakhun.'); }
  }, [meta, labels, rows]);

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
  const shipmentCosts = ['CNF & Others', 'Transport Cost', 'Labour Bill & Other', 'Container Cost', 'Other China Cost', 'LC COMMISSION', 'LC INSURANCE', 'LC DOC COST', 'warehouse + load'];

  function cell(r, i, k) {
    if (k === 'sn') return i + 1;
    if (k === 'days') return days(toISO(r.date), meta.release);
    if (k === 'bill') return fmt(bill(r));
    if (k === 'balance') return <span className={balance(r) < 0 ? 'neg' : ''}>{fmt(balance(r))}</span>;
    const props = { value: r[k], 'aria-label': `${labels[k]} ${i + 1}`, onChange: (e) => edit(i, k, e.target.value), className: k };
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
            <button onClick={() => exportExcel(rows, labels, meta).catch(() => setError('Excel toiri hoyni. Abar try korun.'))}>Download Excel</button>
          </div>
          <div className="scroll">
            <table>
              <thead><tr>{COLS.map(([k]) => <th key={k}>{labels[k]}</th>)}</tr></thead>
              <tbody>{rows.map((r, i) => <tr key={i}>{COLS.map(([k]) => <td key={k}>{cell(r, i, k)}</td>)}</tr>)}</tbody>
              <tfoot><tr>{COLS.map(([k]) => <td key={k}>{k === 'product' ? 'Total' : totals[k]}</td>)}</tr></tfoot>
            </table>
          </div>
          <div className="summary-preview">
            <table className="summary-table summary-left">
              <tbody>
                <tr><th colSpan="3">Bill Of Lading Weight</th><td>{fmt(sumValue((r) => num(r.oldW)))}</td></tr>
                <tr><th colSpan="3">Total CBM</th><td>{meta.cbm ? fmt(num(meta.cbm)) : ''}</td></tr>
                <tr><th colSpan="3">Total BL CTN</th><td>{meta.blCtn ? fmt(num(meta.blCtn)) : ''}</td></tr>
                <tr><th colSpan="3">TOTAL CTN</th><td>{fmt(sumValue((r) => num(r.ctn)))}</td></tr>
                <tr><th colSpan="3">Total LC Amount ($)</th><td /></tr>
                <tr><th colSpan="3">LC COMMISSION</th><td /></tr>
                <tr><th colSpan="3">LC INSURANCE</th><td /></tr>
                <tr><th colSpan="3">LC DOC PROC FEE</th><td /></tr>
                <tr className="summary-highlight"><th colSpan="3">TOTAL LC COST</th><td>{fmt(0)}</td></tr>
                <tr><th>Container Cost ($)</th><td /><th>Local</th><td /></tr>
                <tr><th>Other China Cost (RMB)</th><td /><th>Local</th><td /></tr>
                <tr><th colSpan="3">LC NO-{meta.lcNumber} Date: {lcDate}</th><td /></tr>
                <tr><th colSpan="3">LC VALUE ($)</th><td /></tr>
              </tbody>
            </table>
            <table className="summary-table summary-right">
              <thead><tr className="summary-heading"><th colSpan="2">Shipment Tax</th></tr></thead>
              <tbody>
                {shipmentCosts.map((label) => <tr key={label}><th>{label}</th><td /></tr>)}
                <tr className="summary-highlight"><th>Total Cost</th><td>{fmt(0)}</td></tr>
                <tr className="summary-sale"><th>TOTAL SALE</th><td>{displayAmount(saleTotal)}</td></tr>
                <tr><th>TOTAL RECEIVED</th><td>{displayAmount(receivedTotal)}</td></tr>
                <tr className="summary-highlight"><th>TOTAL DUE</th><td>{displayAmount(dueTotal)}</td></tr>
                <tr className="summary-sale"><th>NET PROFIT</th><td>{displayAmount(saleTotal)}</td></tr>
              </tbody>
            </table>
          </div>
        </>
      )}
    </main>
  );
}
