/**
 * Criar Painel Equipe — rode na planilha-banco (Controle_Descargas_Banco).
 * Cria a aba "Painel" com fórmulas que leem as tabelas do suplemento (tViagens e tClientes).
 * Ela se atualiza sozinha a cada lançamento feito no suplemento.
 * Mostra os veículos que estão no cliente (chegada lançada e saída em branco), com
 * segmentações (vários itens com Ctrl+clique) por negócio, gerente e tempo no cliente.
 * Diária = cada 24 horas completas no cliente.
 * As listas das segmentações ficam na aba oculta "Filtros" (tabelas tFNeg, tFGer, tFTempo).
 * Rode de novo quando aparecer negócio ou gerente novo: recria só as abas Painel e Filtros.
 * No fim deixa visível só a aba Painel (as outras ficam ocultas, sem apagar nada).
 */
function main(workbook: ExcelScript.Workbook): string {
  const tc = workbook.getTable("tClientes"), tv = workbook.getTable("tViagens");
  if (!tc || !tv)
    return "Não achei as tabelas tClientes e tViagens. Rode este script na planilha-banco do suplemento.";

  // reexibe as abas antes (não dá para apagar a única aba visível); no fim oculta de novo
  workbook.getWorksheets().forEach(w => w.setVisibility(ExcelScript.SheetVisibility.visible));
  const antiga = workbook.getWorksheet("Painel");
  if (antiga) antiga.delete();
  const velhaF = workbook.getWorksheet("Filtros");
  if (velhaF) velhaF.delete();

  /* ---------- listas das segmentações (aba Filtros) ---------- */
  const negs = juntarListas([
    colunaDaAba(workbook, "BASE ITENS", "NEGOCIO AGRUP"),
    colunaDaTabela(workbook, "tNegocios", 0),
    colunaDaTabela(workbook, "tClientes", indiceCol(tc, "Negócio")),
    ["SEM NEGÓCIO"]]);
  const gers = juntarListas([
    colunaDaAba(workbook, "ESTRUTURA COMERCIAL", "NM_TATICO"),
    colunaDaTabela(workbook, "tGerentes", 0),
    colunaDaTabela(workbook, "tClientes", indiceCol(tc, "Gerente")),
    ["SEM GERENTE"]]);
  const faixas = ["Até 4h", "4h a 24h", "Em diária (24h+)"];

  const wf = workbook.addWorksheet("Filtros");
  const tNeg = criarLista(wf, 0, "Negócio", negs, "tFNeg");
  const tGer = criarLista(wf, 2, "Gerente", gers, "tFGer");
  const tTmp = criarLista(wf, 4, "Tempo no cliente", faixas, "tFTempo");
  wf.getRange("G1").setValue("Listas das segmentações da aba Painel. Não apague esta aba.");

  /* ---------- aba Painel ---------- */
  const ws = workbook.addWorksheet("Painel");
  ws.setPosition(0);
  ws.setShowGridlines(false);
  ws.setTabColor("#1B2952");
  const NAVY = "#1B2952", CINZA = "#55607A";

  // larguras: A margem, B:C segmentações, D espaço, E..N lista
  const larg = [2, 17, 17, 3, 14, 10, 15, 26, 14, 18, 18, 15, 13, 11, 4];
  larg.forEach((w, i) => ws.getRangeByIndexes(0, i, 1, 1).getFormat().setColumnWidth(w * 5.5));

  const t = ws.getRange("B2"); t.setValue("Veículos no cliente — CD Duque de Caxias (603)");
  t.getFormat().getFont().setSize(20); t.getFormat().getFont().setBold(true); t.getFormat().getFont().setColor(NAVY);
  const s = ws.getRange("B3");
  s.setFormula('="Atualiza sozinho a cada lançamento do suplemento · agora: "&TEXT(NOW(),"dd/mm")&"/"&YEAR(NOW())&" "&TEXT(NOW(),"hh:mm")');
  s.getFormat().getFont().setColor(CINZA);

  const dica = ws.getRange("B5");
  dica.setValue("Filtros: clique para escolher, Ctrl+clique para marcar vários.");
  dica.getFormat().getFont().setColor(CINZA); dica.getFormat().getFont().setItalic(true); dica.getFormat().getFont().setSize(9);

  // indicadores (linha 7 rótulo, linha 8 valor) — seguem os filtros
  const kp: [string, string, string, string][] = [
    ["E7", "Viagens em andamento", '=COUNTIFS(tViagens[Viagem],"<>",tViagens[Finalizada em],"")', NAVY],
    ["G7", "Veículos no cliente", '=IF(ISNUMBER(INDEX($E$12#,1,8)),ROWS($E$12#),0)', NAVY],
    ["I7", "Acima de 4h", '=IF(G8>0,SUM(--(INDEX($E$12#,0,9)>=4/24)),0)', "#8A5A06"],
    ["K7", "Em diária (24h+)", '=IF(G8>0,SUM(--(INDEX($E$12#,0,9)>=1)),0)', "#B4362F"],
    ["M7", "Maior espera", '=IF(G8>0,MAX(INDEX($E$12#,0,9)),0)', NAVY]];
  kp.forEach(k => {
    const l = ws.getRange(k[0]); l.setValue(k[1]); l.getFormat().getFont().setColor(CINZA); l.getFormat().getFont().setSize(9); l.getFormat().getFont().setBold(true);
    const v = l.getOffsetRange(1, 0); v.setFormula(k[2]); v.getFormat().getFont().setSize(20); v.getFormat().getFont().setBold(true); v.getFormat().getFont().setColor(k[3]);
    v.getFormat().setHorizontalAlignment(ExcelScript.HorizontalAlignment.left);
    l.getResizedRange(1, 1).getFormat().getFill().setColor("#F4F6FA");
  });
  ws.getRange("M8").setNumberFormat('[h]"h"mm');

  const cab = ["Viagem", "Placa", "Transportadora", "Cliente", "Negócio", "Gerente", "Status", "Chegada", "Tempo no cliente", "Dias em diária"];
  const h = ws.getRange("E11:N11"); h.setValues([cab]);
  h.getFormat().getFill().setColor(NAVY); h.getFormat().getFont().setColor("#FFFFFF"); h.getFormat().getFont().setBold(true);

  // lista: uma fórmula só. Item visível na segmentação = SUBTOTAL(103) da linha da lista.
  // Tudo visível (nada marcado) = não filtra, assim item novo que não está na lista também aparece.
  ws.getRange("E12").setFormula(
    '=LET(ch,tClientes[Chegada],sa,tClientes[Saída],ng,tClientes[Negócio],gr,tClientes[Gerente],vg,tClientes[Viagem],tp,NOW()-ch,' +
    'fx,IF(tp>=1,"Em diária (24h+)",IF(tp>=4/24,"4h a 24h","Até 4h")),' +
    'ln,tFNeg[Negócio],vn,SUBTOTAL(103,OFFSET(INDEX(ln,1),SEQUENCE(ROWS(ln))-1,0)),' +
    'lg,tFGer[Gerente],vgr,SUBTOTAL(103,OFFSET(INDEX(lg,1),SEQUENCE(ROWS(lg))-1,0)),' +
    'lt,tFTempo[Tempo no cliente],vt,SUBTOTAL(103,OFFSET(INDEX(lt,1),SEQUENCE(ROWS(lt))-1,0)),' +
    'okN,IF(SUM(vn)=ROWS(ln),1,ISNUMBER(XMATCH(ng,FILTER(ln,vn)))),' +
    'okG,IF(SUM(vgr)=ROWS(lg),1,ISNUMBER(XMATCH(gr,FILTER(lg,vgr)))),' +
    'okT,IF(SUM(vt)=ROWS(lt),1,ISNUMBER(XMATCH(fx,FILTER(lt,vt)))),' +
    'm,ISNUMBER(ch)*(sa="")*okN*okG*okT,' +
    'IF(SUM(m)=0,"Nenhum veículo no cliente com esses filtros.",' +
    'LET(v,FILTER(vg,m),c,FILTER(ch,m),' +
    'SORTBY(HSTACK(v,XLOOKUP(v,tViagens[Viagem],tViagens[Placa],""),XLOOKUP(v,tViagens[Viagem],tViagens[Transportadora],""),' +
    'FILTER(tClientes[Cliente],m),FILTER(ng,m),FILTER(gr,m),XLOOKUP(v,tViagens[Viagem],tViagens[Status],""),c,NOW()-c,INT(NOW()-c)),c,1))))');
  ws.getRange("L12:L1500").setNumberFormat("dd/mm hh:mm");
  ws.getRange("M12:M1500").setNumberFormat('[h]"h"mm');
  ws.getRange("N12:N1500").setNumberFormat('0;-0;"–"');
  ws.getRange("N12:N1500").getFormat().setHorizontalAlignment(ExcelScript.HorizontalAlignment.center);

  // cores do tempo no cliente: verde até 4h, amarelo de 4h a 24h, vermelho em diária
  const tempo = ws.getRange("M12:M1500");
  tempo.getFormat().getFont().setColor("#107C41"); tempo.getFormat().getFont().setBold(true);
  const vermelho = tempo.addConditionalFormat(ExcelScript.ConditionalFormatType.cellValue).getCellValue();
  vermelho.setRule({ formula1: "=1", operator: ExcelScript.ConditionalCellValueOperator.greaterThanOrEqual });
  vermelho.getFormat().getFill().setColor("#FDE7E9"); vermelho.getFormat().getFont().setColor("#A4262C");
  const amarelo = tempo.addConditionalFormat(ExcelScript.ConditionalFormatType.cellValue).getCellValue();
  amarelo.setRule({ formula1: "=4/24", formula2: "=0.99999", operator: ExcelScript.ConditionalCellValueOperator.between });
  amarelo.getFormat().getFill().setColor("#FFF4CE"); amarelo.getFormat().getFont().setColor("#8A5A06");

  const zebra = ws.getRange("E12:N1500").addConditionalFormat(ExcelScript.ConditionalFormatType.custom).getCustom();
  zebra.getRule().setFormula('=AND($E12<>"",MOD(ROW(),2)=0)');
  zebra.getFormat().getFill().setColor("#F4F6FA");

  ws.getRange("E10").setValue("Mais antigo no cliente primeiro. Diária = cada 24 horas completas no cliente.");
  ws.getRange("E10").getFormat().getFont().setColor(CINZA); ws.getRange("E10").getFormat().getFont().setItalic(true);

  // segmentações à esquerda da lista
  const sls: [ExcelScript.Table, string, number, number][] = [[tNeg, "Negócio", 100, 190], [tGer, "Gerente", 300, 260], [tTmp, "Tempo no cliente", 570, 115]];
  sls.forEach(x => {
    const sl = workbook.addSlicer(x[0], x[1], ws);
    sl.setLeft(12); sl.setTop(x[2]); sl.setWidth(185); sl.setHeight(x[3]);
  });

  // só a aba Painel fica à vista; as demais ficam ocultas (nada é apagado)
  let ocultas = 0;
  workbook.getWorksheets().forEach(w => {
    if (w.getName() !== "Painel") { w.setVisibility(ExcelScript.SheetVisibility.hidden); ocultas++; }
  });
  ws.activate();
  ws.getRange("E12").select();
  return "Aba Painel criada com segmentações (" + negs.length + " negócios, " + gers.length + " gerentes). " + ocultas + " abas ocultas.";
}

function criarLista(wf: ExcelScript.Worksheet, col: number, titulo: string, itens: string[], nome: string): ExcelScript.Table {
  const rg = wf.getRangeByIndexes(0, col, itens.length + 1, 1);
  rg.setNumberFormat("@");
  rg.setValues([[titulo]].concat(itens.map(x => [x])));
  const tb = wf.addTable(rg, true);
  tb.setName(nome);
  rg.getFormat().setColumnWidth(160);
  return tb;
}

function indiceCol(tb: ExcelScript.Table, nome: string): number {
  const hs = tb.getHeaderRowRange().getValues()[0].map(x => String(x));
  return hs.indexOf(nome);
}

function colunaDaTabela(workbook: ExcelScript.Workbook, nome: string, idx: number): string[] {
  const tb = workbook.getTable(nome);
  if (!tb || idx < 0 || tb.getRowCount() === 0) return [];
  return tb.getRangeBetweenHeaderAndTotal().getValues().map(r => String(r[idx]));
}

function colunaDaAba(workbook: ExcelScript.Workbook, aba: string, cabecalho: string): string[] {
  const w = workbook.getWorksheet(aba);
  if (!w) return [];
  const u = w.getUsedRange(true);
  if (!u) return [];
  const v = u.getValues();
  if (v.length < 2) return [];
  const j = v[0].map(x => String(x).trim().toUpperCase()).indexOf(cabecalho.toUpperCase());
  if (j < 0) return [];
  return v.slice(1).map(r => String(r[j]));
}

function juntarListas(listas: string[][]): string[] {
  const vistos: string[] = [], out: string[] = [];
  listas.forEach(l => l.forEach(x => {
    const s = String(x).trim();
    const k = s.toUpperCase();
    if (s && vistos.indexOf(k) < 0) { vistos.push(k); out.push(s); }
  }));
  const fixo = out.filter(x => x.toUpperCase().indexOf("SEM ") === 0);
  const resto = out.filter(x => x.toUpperCase().indexOf("SEM ") !== 0).sort((a, b) => a.localeCompare(b));
  return resto.concat(fixo);
}
