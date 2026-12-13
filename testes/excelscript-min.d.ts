/* Subconjunto da API ExcelScript usado pelos scripts de power-automate/ (só para checar tipos com tsc). */
declare namespace ExcelScript {
  enum ChartType { barClustered = "BarClustered", columnClustered = "ColumnClustered", lineMarkers = "LineMarkers" }
  enum ChartSeriesBy { auto = "Auto", columns = "Columns", rows = "Rows" }
  enum ClearApplyTo { all = "All", formats = "Formats", contents = "Contents" }
  enum HorizontalAlignment { general = "General", left = "Left", center = "Center", right = "Right" }
  interface RangeFont { setBold(b: boolean): void; setItalic(b: boolean): void; setColor(c: string): void; setSize(n: number): void; }
  interface RangeFill { setColor(c: string): void; }
  interface RangeFormat { getFont(): RangeFont; getFill(): RangeFill; setColumnWidth(w: number): void; setWrapText(b: boolean): void; setHorizontalAlignment(a: HorizontalAlignment): void; }
  interface Range { getValues(): (string|number|boolean)[][]; setValues(v: (string|number|boolean)[][]): void; getResizedRange(r: number, c: number): Range; getRow(i: number): Range; setNumberFormat(f: string): void; setColumnHidden(h: boolean): void; clear(a?: ClearApplyTo): void; getFormat(): RangeFormat; }
  interface ChartTitle { setText(t: string): void; }
  interface ChartLegend { setVisible(v: boolean): void; }
  interface Chart { getTitle(): ChartTitle; getLegend(): ChartLegend; setPosition(a: string | Range, b?: string | Range): void; delete(): void; }
  interface TableColumn { getRangeBetweenHeaderAndTotal(): Range; }
  interface Table { getHeaderRowRange(): Range; getRangeBetweenHeaderAndTotal(): Range; getRowCount(): number; addRows(i: number, v: (string|number|boolean)[][]): void; getColumnByName(n: string): TableColumn | undefined; setName(n: string): void; }
  interface Worksheet { getRange(a: string): Range; getRangeByIndexes(r: number, c: number, nr: number, nc: number): Range; addTable(r: Range, h: boolean): Table;
    getCharts(): Chart[]; addChart(t: ChartType, r: Range, s?: ChartSeriesBy): Chart; setPosition(p: number): void; setShowGridlines(b: boolean): void; setTabColor(c: string): void; }
  interface Workbook { getTable(n: string): Table | undefined; getWorksheet(n: string): Worksheet | undefined; addWorksheet(n: string): Worksheet; }
}
