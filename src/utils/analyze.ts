import type { Analysis, ChartKind, ColumnKind, DataColumn, SelectionSnapshot } from "../types";

const empty = (value: unknown) => value === "" || value === null || value === undefined;
const isNumeric = (value: unknown): value is number => typeof value === "number" && Number.isFinite(value);
const looksLikeDateFormat = (format: string) => /[dmy]/i.test(format) && /[/\-]/.test(format);

function detectKind(values: unknown[], formats: string[]): ColumnKind {
  const filled = values.map((value, index) => ({ value, format: formats[index] ?? "" })).filter(({ value }) => !empty(value));
  if (!filled.length) return "empty";
  const formattedDates = filled.filter(({ value, format }) => isNumeric(value) && looksLikeDateFormat(format)).length;
  if (formattedDates / filled.length >= 0.6) return "date";
  const numericCount = filled.filter(({ value }) => isNumeric(value)).length;
  if (numericCount / filled.length >= 0.7) return "numeric";
  const parsedDates = filled.filter(({ value }) => typeof value === "string" && !Number.isNaN(Date.parse(value))).length;
  if (parsedDates / filled.length >= 0.7) return "date";
  return "category";
}

export function analyzeSelection(selection: SelectionSnapshot): Analysis {
  const cells = selection.values;
  if (!cells.length || !cells[0]?.length) throw new Error("Select a non-empty range of cells first.");
  if (cells.length < 2 && cells[0].length < 2) throw new Error("Select at least two rows or two columns so VizExcel can compare values.");
  const width = Math.max(...cells.map((row) => row.length));
  const rows = cells.map((row) => Array.from({ length: width }, (_, index) => row[index] ?? ""));
  const headerRatio = rows[0].filter((value) => typeof value === "string" && value.trim() !== "").length / width;
  const hasHeader = rows.length > 1 && headerRatio >= 0.5;
  const headers = hasHeader
    ? rows[0].map((value, index) => String(value || `Column ${index + 1}`).trim())
    : Array.from({ length: width }, (_, index) => `Column ${index + 1}`);
  const data = hasHeader ? rows.slice(1) : rows;
  const columns: DataColumn[] = Array.from({ length: width }, (_, columnIndex) => {
    const values = data.map((row) => row[columnIndex]);
    const offset = hasHeader ? 1 : 0;
    const formats = data.map((_, rowIndex) => selection.numberFormats[offset + rowIndex]?.[columnIndex] ?? "");
    return { name: headers[columnIndex], kind: detectKind(values, formats), index: columnIndex, values };
  });
  const categories = columns.find((column) => column.kind === "category" || column.kind === "date");
  const numericColumns = columns.filter((column) => column.kind === "numeric");
  const rowCount = data.filter((row) => row.some((value) => !empty(value))).length;
  const labels = categories
    ? categories.values.map((value, index) => {
      const display = selection.texts[(hasHeader ? 1 : 0) + index]?.[categories.index];
      return empty(value) ? `Row ${index + 1}` : display || String(value);
    })
    : data.map((_, index) => String(index + 1));
  const series = numericColumns.map((column) => ({
    name: column.name,
    columnIndex: column.index,
    values: column.values.map((value) => isNumeric(value) ? value : Number.NaN),
  }));
  if (!series.length) throw new Error("No numeric values were found. Include at least one column or row of numbers.");

  let recommendation: ChartKind = "column";
  let reason = "Compare numeric values across the selected rows.";
  if (categories?.kind === "date") {
    recommendation = "line";
    reason = "A date field with numeric values is easiest to read as a trend over time.";
  } else if (numericColumns.length === 2 && !categories) {
    recommendation = "scatter";
    reason = "Two numeric fields can show how one variable relates to the other.";
  } else if (categories && numericColumns.length === 1) {
    const values = series[0].values.filter(Number.isFinite);
    const nonNegative = values.length > 0 && values.every((value) => value >= 0);
    const fewCategories = new Set(labels).size <= 6;
    recommendation = nonNegative && fewCategories && rowCount > 1 ? "pie" : "column";
    reason = recommendation === "pie"
      ? "A few non-negative category values can show each category’s share of the total."
      : "Compare a numeric measure across categories.";
  } else if (numericColumns.length > 1) {
    recommendation = "column";
    reason = "Multiple numeric series are easiest to compare in a grouped column chart.";
  }
  return { headers, labels, series, columns, rowCount, recommendation, reason, hasHeader, selection };
}
