import { Bar, Line, Pie, Scatter } from "react-chartjs-2";
import {
  CategoryScale,
  Chart as ChartJS,
  Filler,
  Legend,
  LinearScale,
  LineElement,
  PointElement,
  BarElement,
  ArcElement,
  Tooltip,
} from "chart.js";
import type { Analysis, ChartKind } from "../types";

ChartJS.register(CategoryScale, LinearScale, BarElement, LineElement, PointElement, ArcElement, Tooltip, Legend, Filler);

const palette = ["#6258e8", "#32a89a", "#f39b59", "#ed6c8d", "#4388e8", "#a47be8"];

interface Props {
  analysis: Analysis;
  kind: ChartKind;
  title: string;
  color: string;
  showLegend: boolean;
}

export default function ChartPreview({ analysis, kind, title, color, showLegend }: Props) {
  const labels = analysis.labels;
  const chartData: any = {
    labels,
    datasets: analysis.series.map((series) => ({
      label: series.name,
      data: series.values,
      backgroundColor: kind === "pie" ? labels.map((_, i) => palette[i % palette.length]) : color,
      borderColor: kind === "pie" ? "#fff" : color,
      borderWidth: kind === "pie" ? 2 : 2,
      borderRadius: kind === "column" || kind === "bar" ? 5 : undefined,
      fill: kind === "line" ? { target: "origin", above: `${color}14` } : undefined,
      tension: kind === "line" ? 0.35 : undefined,
      pointRadius: kind === "line" ? 3 : undefined,
    })),
  };
  const numeric = analysis.series;
  const scatterData = numeric.length >= 2
    ? [{ label: `${numeric[0].name} vs ${numeric[1].name}`, data: numeric[0].values.map((x, i) => ({ x, y: numeric[1].values[i] })).filter((point) => Number.isFinite(point.x) && Number.isFinite(point.y)), backgroundColor: color }]
    : numeric.map((series) => ({ label: series.name, data: series.values.map((y, x) => ({ x: x + 1, y })).filter((point) => Number.isFinite(point.y)), backgroundColor: color }));
  const options: any = {
    responsive: true,
    maintainAspectRatio: false,
    animation: { duration: 250 },
    plugins: {
      legend: { display: showLegend, position: "bottom" as const, labels: { usePointStyle: true, boxWidth: 7, padding: 18, color: "#6b7280", font: { size: 10 } } },
      title: { display: false },
      tooltip: { backgroundColor: "#171a2c", padding: 10, cornerRadius: 8 },
    },
    indexAxis: kind === "bar" ? "y" as const : "x" as const,
    scales: kind === "pie" ? {} : {
      x: { grid: { display: false }, ticks: { color: "#9296a8", font: { size: 10 }, maxRotation: 0, autoSkip: true }, border: { display: false } },
      y: { grid: { color: "#eff0f5" }, ticks: { color: "#9296a8", font: { size: 10 } }, border: { display: false } },
    },
  };

  return (
    <div className="chart-preview" aria-label={`${title} chart preview`}>
      <div className="preview-title">{title || "Your chart preview"}</div>
      <div className="chart-canvas">
        {kind === "pie" ? <Pie data={chartData} options={options} />
          : kind === "line" ? <Line data={chartData} options={options} />
          : kind === "scatter" ? <Scatter data={{ datasets: scatterData }} options={options} />
          : <Bar data={chartData} options={options} />}
      </div>
    </div>
  );
}
