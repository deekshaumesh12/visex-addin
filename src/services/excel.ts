import type { ChartKind, SelectionSnapshot } from "../types";

export async function readSelection(): Promise<SelectionSnapshot> {
  if (typeof Office === "undefined" || Office.context.host !== Office.HostType.Excel) {
    throw new Error("Open VizExcel inside Excel to read the selected cells.");
  }
  return Excel.run(async (context) => {
    const range = context.workbook.getSelectedRange();
    range.load(["address", "rowCount", "columnCount"]);
    await context.sync();
    if (range.rowCount * range.columnCount > 20000) {
      throw new Error("This selection is very large. Select a smaller range (up to 20,000 cells) to preview it safely.");
    }
    range.load(["values", "text", "numberFormat"]);
    await context.sync();
    return {
      address: range.address,
      values: range.values as SelectionSnapshot["values"],
      texts: range.text as string[][],
      numberFormats: range.numberFormat as string[][],
      rowCount: range.rowCount,
      columnCount: range.columnCount,
    };
  });
}

const nativeChartType: Record<ChartKind, Excel.ChartType> = {
  bar: Excel.ChartType.barClustered,
  column: Excel.ChartType.columnClustered,
  line: Excel.ChartType.lineMarkers,
  pie: Excel.ChartType.pie,
  scatter: Excel.ChartType.xyscatter,
};

export async function insertChart(
  address: string,
  kind: ChartKind,
  title: string,
  color: string,
  showLegend: boolean,
): Promise<void> {
  await Excel.run(async (context) => {
    const sheet = context.workbook.worksheets.getActiveWorksheet();
    const source = context.workbook.getSelectedRange();
    source.load("address");
    await context.sync();
    const rangeTail = (value: string) => value.split("!").pop()?.replace(/\$/g, "").toLowerCase();
    if (rangeTail(source.address) !== rangeTail(address)) {
      throw new Error("The worksheet selection changed. Refresh VizExcel to preview the current selection.");
    }
    const chart = sheet.charts.add(nativeChartType[kind], source, Excel.ChartSeriesBy.columns);
    chart.title.text = title.trim() || "Chart";
    chart.title.visible = true;
    chart.legend.visible = showLegend;
    chart.legend.position = Excel.ChartLegendPosition.bottom;
    chart.setPosition("H2", "P18");
    chart.series.load("items");
    await context.sync();
    if (kind !== "pie" && chart.series.items.length > 0) {
      chart.series.items[0].format.fill.setSolidColor(color);
    }
    await context.sync();
  });
}
