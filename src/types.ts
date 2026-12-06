export type ChartKind = "bar" | "column" | "line" | "pie" | "scatter";
export type ColumnKind = "numeric" | "date" | "category" | "empty";

export interface SelectionSnapshot {
  address: string;
  values: (string | number | boolean)[][];
  texts: string[][];
  numberFormats: string[][];
  rowCount: number;
  columnCount: number;
}

export interface DataColumn {
  name: string;
  kind: ColumnKind;
  index: number;
  values: (string | number | boolean)[];
}

export interface Analysis {
  headers: string[];
  labels: string[];
  series: { name: string; values: number[]; columnIndex: number }[];
  columns: DataColumn[];
  rowCount: number;
  recommendation: ChartKind;
  reason: string;
  hasHeader: boolean;
  selection: SelectionSnapshot;
}

export const CHARTS: { kind: ChartKind; label: string; icon: string }[] = [
  { kind: "column", label: "Column", icon: "▥" },
  { kind: "bar", label: "Bar", icon: "▤" },
  { kind: "line", label: "Line", icon: "⌁" },
  { kind: "pie", label: "Pie", icon: "◔" },
  { kind: "scatter", label: "Scatter", icon: "⠿" },
];
