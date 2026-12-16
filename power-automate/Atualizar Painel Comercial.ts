/**
 * Atualizar Painel Comercial — fica no arquivo Painel_Descargas_603 (o que o comercial abre pelo link).
 * O Power Automate passa em "dados" o resultado do script "Dados para Painel Comercial" da planilha-banco.
 * Na 1ª vez monta a aba "Painel" (título, indicadores, filtros e tabela); nas outras só troca as linhas.
 * Diária = cada 24 horas completas no cliente. O tempo é recalculado ao abrir (fórmula com AGORA).
 */
function main(workbook: ExcelScript.Workbook, dados: string): string {
  let d: { atualizado: string, linhas: (string | number)[][] };
  try { d = JSON.parse(dados); } catch (e) { throw new Error("O parâmetro 'dados' não é o resultado do script da planilha-banco."); }
  if (!d || !Array.isArray(d.linhas)) throw new Error("O parâmetro 'dados' veio sem linhas.");

  let ws = workbook.getWorksheet("Painel");
  let t = workbook.getTable("tPainel");
  if (!ws || !t) { const m = montar(workbook); ws = m.ws; t = m.t; }

  // troca as linhas (mais antigo no cliente primeiro)
  // com filtro ligado o Excel não deixa apagar linhas da tabela: limpa os filtros antes
  workbook.getSlicers().forEach(s => s.clearFilters());
  t.getAutoFilter().clearCriteria();
  const n = t.getRowCount();
  if (n > 0) t.deleteRowsAt(0, n);
  const ls = d.linhas.filter(l => Array.isArray(l) && l.length >= 8 && typeof l[7] === "number")
    .sort((a, b) => Number(a[7]) - Number(b[7]))
    .map(l => [String(l[0]), String(l[1]), String(l[2]), String(l[3]), String(l[4]) || "(sem negócio)", String(l[5]) || "(sem gerente)", String(l[6]), Number(l[7]), "", "", "", "", ""]);
  if (ls.length) {
    t.addRows(-1, ls);
    formulas(t);
    // linhas novas herdam o azul do cabeçalho: volta ao estilo da tabela
    const corpo = t.getRangeBetweenHeaderAndTotal().getFormat();
    corpo.getFill().clear(); corpo.getFont().setColor("#1F2328"); corpo.getFont().setBold(false);
    const tc = t.getColumnByName("Tempo no cliente");
    if (tc) coresTempo(tc.getRangeBetweenHeaderAndTotal());  // apagar as linhas leva junto a formatação condicional
  }
  ws.getRange("B3").setValue("Atualizado em " + d.atualizado + " · " + ls.length + " veículo(s) no cliente · o tempo é recalculado ao abrir");
  return "Painel atualizado: " + ls.length + " veículo(s) no cliente.";
}

const COLS = ["Viagem", "Placa", "Transportadora", "Cliente", "Negócio", "Gerente", "Status", "Chegada",
  "Tempo no cliente", "Dias em diária", "Faixa", "c4h", "c24h"];

/** fórmulas das colunas calculadas (precisam existir linhas) */
function formulas(t: ExcelScript.Table) {
  const f: [string, string][] = [
    ["Tempo no cliente", "=NOW()-[@Chegada]"],
    ["Dias em diária", "=INT([@[Tempo no cliente]])"],
    ["Faixa", '=IF([@[Tempo no cliente]]>=1,"Em diária (24h+)",IF([@[Tempo no cliente]]>=4/24,"Acima de 4h","Até 4h"))'],
    ["c4h", "=--([@[Tempo no cliente]]>=4/24)"],
    ["c24h", "=--([@[Tempo no cliente]]>=1)"]];
  f.forEach(x => { const c = t.getColumnByName(x[0]); if (c) c.getRangeBetweenHeaderAndTotal().setFormula(x[1]); });
}

function montar(workbook: ExcelScript.Workbook) {
  const NAVY = "#1B2952", CINZA = "#55607A";
  let ws = workbook.getWorksheet("Painel");
  if (!ws) ws = workbook.addWorksheet("Painel");
  ws.setPosition(0); ws.setShowGridlines(false); ws.setTabColor(NAVY);
  // apaga a planilha vazia padrão, se existir e estiver vazia
  workbook.getWorksheets().forEach(w => { if (w.getName() !== "Painel" && /^(Planilha|Sheet)1$/.test(w.getName()) && !w.getUsedRange()) w.delete(); });

  // larguras: A margem, B..C filtros, D espaço, E..O tabela
  const larg = [2, 16, 16, 2, 11, 10, 15, 26, 14, 18, 18, 13, 13, 11, 16, 4, 4];
  larg.forEach((w, i) => ws!.getRangeByIndexes(0, i, 1, 1).getFormat().setColumnWidth(w * 5.5));

  const t1 = ws.getRange("B2"); t1.setValue("Cargas aguardando descarga — CD Duque de Caxias (603)");
  t1.getFormat().getFont().setSize(20); t1.getFormat().getFont().setBold(true); t1.getFormat().getFont().setColor(NAVY);
  ws.getRange("B3").getFormat().getFont().setColor(CINZA);

  // tabela em E9
  const h = ws.getRangeByIndexes(8, 4, 1, COLS.length); h.setValues([COLS]);
  const t = ws.addTable(h, true); t.setName("tPainel");
  t.setPredefinedTableStyle("TableStyleMedium2");
  t.getHeaderRowRange().getFormat().getFill().setColor(NAVY);
  t.getHeaderRowRange().getFormat().getFont().setColor("#FFFFFF");
  // colunas auxiliares escondidas (contagem dos indicadores)
  ws.getRange("P:Q").setColumnHidden(true);

  const col = (n: string) => t.getColumnByName(n)!.getRangeBetweenHeaderAndTotal().getEntireColumn();
  col("Viagem").setNumberFormat("@"); col("Placa").setNumberFormat("@");   // texto continua texto
  col("Chegada").setNumberFormat("dd/mm hh:mm");
  col("Tempo no cliente").setNumberFormat('[h]"h"mm');
  col("Dias em diária").setNumberFormat('0;-0;"–"');
  col("Dias em diária").getFormat().setHorizontalAlignment(ExcelScript.HorizontalAlignment.center);


  // indicadores (seguem os filtros: SUBTOTAL só conta as linhas visíveis)
  const kp: [string, string, string, string][] = [
    ["E5", "Veículos no cliente", "=SUBTOTAL(103,tPainel[Viagem])", NAVY],
    ["H5", "Acima de 4h", "=SUBTOTAL(109,tPainel[c4h])", "#8A5A06"],
    ["J5", "Em diária (24h+)", "=SUBTOTAL(109,tPainel[c24h])", "#B4362F"],
    ["L5", "Maior espera", "=SUBTOTAL(104,tPainel[Tempo no cliente])", NAVY]];
  kp.forEach(k => {
    const l = ws!.getRange(k[0]); l.setValue(k[1]);
    l.getFormat().getFont().setColor(CINZA); l.getFormat().getFont().setSize(9); l.getFormat().getFont().setBold(true);
    const v = l.getOffsetRange(1, 0); v.setNumberFormat("General"); v.setFormula(k[2]);  // a coluna E é texto (Viagem): sem isso a fórmula vira texto
    v.getFormat().getFont().setSize(20); v.getFormat().getFont().setBold(true); v.getFormat().getFont().setColor(k[3]);
    v.getFormat().setHorizontalAlignment(ExcelScript.HorizontalAlignment.left);
    l.getResizedRange(1, 1).getFormat().getFill().setColor("#F4F6FA");
  });
  ws.getRange("L6").setNumberFormat('[h]"h"mm');
  ws.getRange("E7").setValue("Use os filtros à esquerda (Ctrl+clique marca vários). Mais antigo no cliente primeiro. Diária = cada 24 horas completas.");
  ws.getRange("E7").getFormat().getFont().setColor(CINZA); ws.getRange("E7").getFormat().getFont().setItalic(true);

  // segmentações (filtros de clique) à esquerda
  const fs: [string, number, number][] = [["Negócio", 120, 150], ["Gerente", 280, 230], ["Faixa", 520, 120], ["Status", 650, 120]];
  fs.forEach(f => {
    const sl = workbook.addSlicer(t, f[0], ws!);
    sl.setLeft(12); sl.setTop(f[1]); sl.setWidth(175); sl.setHeight(f[2]);
    if (f[0] === "Faixa") sl.setCaption("Tempo no cliente");
  });
  return { ws: ws, t: t };
}

// tempo no cliente: verde até 4h, amarelo acima de 4h, vermelho em diária (24h+)
function coresTempo(rg: ExcelScript.Range) {
  rg.getFormat().getFont().setColor("#107C41"); rg.getFormat().getFont().setBold(true);
  rg.clearAllConditionalFormats();
  const verm = rg.addConditionalFormat(ExcelScript.ConditionalFormatType.cellValue).getCellValue();
  verm.setRule({ formula1: "=1", operator: ExcelScript.ConditionalCellValueOperator.greaterThanOrEqual });
  verm.getFormat().getFill().setColor("#FDE7E9"); verm.getFormat().getFont().setColor("#A4262C");
  const amar = rg.addConditionalFormat(ExcelScript.ConditionalFormatType.cellValue).getCellValue();
  amar.setRule({ formula1: "=4/24", formula2: "=0.99999", operator: ExcelScript.ConditionalCellValueOperator.between });
  amar.getFormat().getFill().setColor("#FFF4CE"); amar.getFormat().getFont().setColor("#8A5A06");
}
