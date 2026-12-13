declare namespace ExcelScript {
  interface Range { getValues(): (string|number|boolean)[][]; setValues(v: (string|number|boolean)[][]): void; getResizedRange(r: number, c: number): Range; getRow(i: number): Range; setNumberFormat(f: string): void; setColumnHidden(h: boolean): void; }
  interface TableColumn { getRangeBetweenHeaderAndTotal(): Range; }
  interface Table { getHeaderRowRange(): Range; getRangeBetweenHeaderAndTotal(): Range; getRowCount(): number; addRows(i: number, v: (string|number|boolean)[][]): void; getColumnByName(n: string): TableColumn | undefined; setName(n: string): void; }
  interface Worksheet { getRange(a: string): Range; addTable(r: Range, h: boolean): Table; }
  interface Workbook { getTable(n: string): Table | undefined; getWorksheet(n: string): Worksheet | undefined; addWorksheet(n: string): Worksheet; }
}
