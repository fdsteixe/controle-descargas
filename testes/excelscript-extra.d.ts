declare namespace ExcelScript {
  enum SheetVisibility { visible = "Visible", hidden = "Hidden", veryHidden = "VeryHidden" }
  enum ConditionalFormatType { cellValue = "CellValue", custom = "Custom" }
  enum ConditionalCellValueOperator { between = "Between", greaterThanOrEqual = "GreaterThanOrEqual" }
  interface ConditionalRangeFont { setColor(c: string): void; }
  interface RangeFill { clear(): void; }
  interface ConditionalRangeFill { setColor(c: string): void; }
  interface ConditionalRangeFormat { getFill(): ConditionalRangeFill; getFont(): ConditionalRangeFont; }
  interface CellValueConditionalFormat { setRule(r: { formula1: string, formula2?: string, operator: ConditionalCellValueOperator }): void; getFormat(): ConditionalRangeFormat; }
  interface ConditionalFormatRule { setFormula(f: string): void; }
  interface CustomConditionalFormat { getRule(): ConditionalFormatRule; getFormat(): ConditionalRangeFormat; }
  interface ConditionalFormat { getCellValue(): CellValueConditionalFormat; getCustom(): CustomConditionalFormat; }
  interface DataValidation { setRule(r: { list: { inCellDropDown: boolean, source: string } }): void; }
  interface Range { setValue(v: string | number): void; setFormula(f: string): void; getOffsetRange(r: number, c: number): Range; getDataValidation(): DataValidation;
    addConditionalFormat(t: ConditionalFormatType): ConditionalFormat; select(): void; getEntireColumn(): Range; clearAllConditionalFormats(): void; }
  interface RangeFormat { setRowHeight(h: number): void; }
  interface Worksheet { delete(): void; getName(): string; getUsedRange(valuesOnly?: boolean): Range | undefined; setVisibility(v: SheetVisibility): void; activate(): void; }
  interface Table { deleteRowsAt(i: number, n?: number): void; setPredefinedTableStyle(s: string): void; getAutoFilter(): AutoFilter; }
  interface AutoFilter { clearCriteria(): void; }
  interface Slicer { setLeft(n: number): void; setTop(n: number): void; setWidth(n: number): void; setHeight(n: number): void; setCaption(s: string): void; clearFilters(): void; }
  interface Workbook { getWorksheets(): Worksheet[]; addSlicer(src: Table, field: string, dest: Worksheet): Slicer; getSlicers(): Slicer[]; }
}
declare var console: { log(...a: unknown[]): void };
