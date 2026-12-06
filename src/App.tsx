import { useCallback, useEffect, useMemo, useState } from "react";
import ChartPreview from "./components/ChartPreview";
import { insertChart, readSelection } from "./services/excel";
import { CHARTS, type Analysis, type ChartKind } from "./types";
import { analyzeSelection } from "./utils/analyze";

const swatches = ["#6258e8", "#397de0", "#19a58e", "#e99748", "#d85477"];

export default function App() {
  const [analysis, setAnalysis] = useState<Analysis | null>(null);
  const [chartKind, setChartKind] = useState<ChartKind>("column");
  const [chartTitle, setChartTitle] = useState("");
  const [color, setColor] = useState(swatches[0]);
  const [showLegend, setShowLegend] = useState(true);
  const [loading, setLoading] = useState(true);
  const [generating, setGenerating] = useState(false);
  const [error, setError] = useState("");
  const [message, setMessage] = useState("");
  const [inExcel, setInExcel] = useState(false);

  const refresh = useCallback(async (quiet = false) => {
    if (!quiet) setLoading(true);
    setError("");
    setMessage("");
    try {
      const selection = await readSelection();
      const next = analyzeSelection(selection);
      setAnalysis(next);
      setChartKind(next.recommendation);
      const category = next.columns.find((column) => column.kind === "category" || column.kind === "date");
      const measure = next.series[0]?.name;
      setChartTitle(category && measure ? `${measure} by ${category.name}` : `${measure ?? "Data"} overview`);
      setInExcel(true);
    } catch (cause) {
      setAnalysis(null);
      setError(cause instanceof Error ? cause.message : "Unable to read the current selection.");
    } finally {
      if (!quiet) setLoading(false);
    }
  }, []);

  useEffect(() => {
    let attached = false;
    let active = true;
    const onSelectionChanged = async () => { await refresh(true); };
    void Office.onReady(async (info) => {
      if (!active) return;
      if (info.host === Office.HostType.Excel) {
        setInExcel(true);
        await refresh();
        if (!active) return;
        try {
          await Excel.run(async (context) => {
            context.workbook.onSelectionChanged.add(onSelectionChanged);
            await context.sync();
          });
          attached = true;
        } catch { /* Selection refresh remains available through the button. */ }
      } else {
        setLoading(false);
        setInExcel(false);
      }
    });
    return () => {
      active = false;
      if (attached && typeof Office !== "undefined" && Office.context.host === Office.HostType.Excel) {
        void Excel.run(async (context) => {
          context.workbook.onSelectionChanged.remove(onSelectionChanged);
          await context.sync();
        }).catch(() => undefined);
      }
    };
  }, [refresh]);

  const headerInfo = useMemo(() => analysis?.columns.map((column) => column.kind).filter((kind) => kind !== "empty") ?? [], [analysis]);

  async function generate() {
    if (!analysis) return;
    setGenerating(true);
    setError("");
    setMessage("");
    try {
      await insertChart(analysis.selection.address, chartKind, chartTitle, color, showLegend);
      setMessage(`Added ${chartKind} chart to the active worksheet.`);
    } catch (cause) {
      setError(cause instanceof Error ? cause.message : "Excel could not add the chart. Refresh the selection and try again.");
    } finally {
      setGenerating(false);
    }
  }

  return (
    <main className="app-shell">
      <header className="topbar">
        <div className="brand-mark" aria-hidden="true"><span /><span /><span /></div>
        <div className="brand-copy"><strong>VizExcel</strong><small>DATA, MADE CLEAR</small></div>
        <div className={`connection ${inExcel ? "connected" : "disconnected"}`}><i />{inExcel ? "Excel connected" : "Excel only"}</div>
      </header>

      <section className="intro">
        <div className="eyebrow">SMART VISUALIZATION</div>
        <h1>Make your data<br /><span>make a point.</span></h1>
        <p>Choose a range in Excel. We’ll find the story in it.</p>
      </section>

      <section className="panel selection-panel">
        <div className="section-heading"><div><span className="step">01</span><h2>Selected data</h2></div>
          <button className="icon-button" onClick={() => void refresh()} title="Refresh selection" aria-label="Refresh selection">↻</button>
        </div>
        {analysis ? <>
          <div className="range-row"><span className="range-icon">▦</span><strong>{analysis.selection.address.split("!").pop()}</strong><span className="range-sheet">Current sheet</span></div>
          <div className="data-stats"><div><strong>{analysis.rowCount}</strong><span>rows</span></div><b /><div><strong>{analysis.selection.columnCount}</strong><span>columns</span></div><b /><div><strong>{headerInfo.length}</strong><span>fields</span></div></div>
          <div className="field-list">{analysis.columns.filter((column) => column.kind !== "empty").slice(0, 5).map((column) => <span className="field-chip" key={column.index}><i className={column.kind === "numeric" ? "type-number" : column.kind === "date" ? "type-date" : "type-text"}>{column.kind === "numeric" ? "#" : column.kind === "date" ? "◷" : "A"}</i>{column.name}</span>)}{analysis.columns.length > 5 && <span className="more-fields">+{analysis.columns.length - 5} more</span>}</div>
        </> : <div className="empty-selection"><span className="empty-icon">▦</span><div><strong>{loading ? "Reading selection…" : "Select data in your worksheet"}</strong><p>{loading ? "Connecting to the active workbook" : "Highlight a range with labels and at least one numeric field."}</p></div></div>}
      </section>

      {analysis && <>
        <section className="recommendation">
          <div className="recommend-icon">✦</div><div><span className="eyebrow">OUR RECOMMENDATION</span><p><strong>{CHARTS.find((item) => item.kind === analysis.recommendation)?.label} chart</strong> <span>— {analysis.reason}</span></p></div>
        </section>

        <section className="panel preview-panel">
          <div className="section-heading"><div><span className="step">02</span><h2>Chart preview</h2></div><span className="live-badge"><i /> LIVE</span></div>
          <ChartPreview analysis={analysis} kind={chartKind} title={chartTitle} color={color} showLegend={showLegend} />
        </section>

        <section className="chart-picker">
          <div className="picker-title"><span className="step">03</span><h2>Chart type</h2><span>Switch it up</span></div>
          <div className="chart-options">{CHARTS.map((chart) => <button key={chart.kind} className={`chart-option ${chartKind === chart.kind ? "active" : ""}`} onClick={() => setChartKind(chart.kind)} aria-pressed={chartKind === chart.kind}><span className="chart-option-icon">{chart.icon}</span><span>{chart.label}</span></button>)}</div>
        </section>

        <section className="panel customize-panel">
          <div className="section-heading"><div><span className="step">04</span><h2>Customize</h2></div></div>
          <label className="input-label" htmlFor="chart-title">Chart title</label>
          <input id="chart-title" className="title-input" value={chartTitle} onChange={(event) => setChartTitle(event.target.value)} maxLength={80} placeholder="Add a descriptive title" />
          <div className="customize-row"><div><span className="input-label">Accent color</span><div className="swatches" role="group" aria-label="Chart color">{swatches.map((swatch) => <button key={swatch} className={`swatch ${color === swatch ? "selected" : ""}`} style={{ "--swatch": swatch } as React.CSSProperties} onClick={() => setColor(swatch)} aria-label={`Use ${swatch}`} aria-pressed={color === swatch} />)}</div></div>
            <label className="legend-toggle"><input type="checkbox" checked={showLegend} onChange={(event) => setShowLegend(event.target.checked)} /><span className="toggle-track" /><span>Legend</span></label>
          </div>
        </section>
      </>}

      {error && <div className="feedback error" role="alert"><span>!</span>{error}<button onClick={() => void refresh()}>Refresh</button></div>}
      {message && <div className="feedback success" role="status"><span>✓</span>{message}</div>}

      <footer className="footer">
        <button className="generate-button" disabled={!analysis || loading || generating} onClick={() => void generate()}>
          {generating ? <><span className="spinner" /> Adding to Excel…</> : <>Generate chart in Excel <span>↗</span></>}
        </button>
        <p>Native, editable Excel chart · Your data stays in this workbook</p>
      </footer>
    </main>
  );
}
