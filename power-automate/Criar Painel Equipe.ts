/**
 * Criar Painel Equipe — rode UMA vez na planilha-banco (Controle_Descargas_Banco).
 * Cria a aba "Painel" com fórmulas que leem as tabelas do suplemento (tViagens e tClientes).
 * Ela se atualiza sozinha a cada lançamento feito no suplemento: não precisa rodar de novo.
 * Mostra os veículos que estão no cliente (chegada lançada e saída em branco), com filtros
 * por negócio, gerente e tempo. Diária = cada 24 horas completas no cliente.
 * Se a aba "Painel" já existir, ela é apagada e criada de novo (só a aba do painel).
 */
function main(workbook: ExcelScript.Workbook): string {
  if (!workbook.getTable("tClientes") || !workbook.getTable("tViagens"))
    return "Não achei as tabelas tClientes e tViagens. Rode este script na planilha-banco do suplemento.";

  const antiga = workbook.getWorksheet("Painel");
  if (antiga) antiga.delete();
  const ws = workbook.addWorksheet("Painel");
  ws.setPosition(0);
  ws.setShowGridlines(false);
  ws.setTabColor("#1B2952");

  const NAVY = "#1B2952", CINZA = "#55607A";

  // larguras: A margem, B..L tabela
  const larg = [2, 14, 10, 15, 26, 14, 18, 18, 15, 13, 11, 4];
  larg.forEach((w, i) => ws.getRangeByIndexes(0, i, 1, 1).getFormat().setColumnWidth(w * 5.5));

  // título
  const t = ws.getRange("B2"); t.setValue("Veículos no cliente — CD Duque de Caxias (603)");
  t.getFormat().getFont().setSize(20); t.getFormat().getFont().setBold(true); t.getFormat().getFont().setColor(NAVY);
  const s = ws.getRange("B3");
  s.setFormula('="Atualiza sozinho a cada lançamento do suplemento · agora: "&TEXT(NOW(),"dd/mm")&"/"&YEAR(NOW())&" "&TEXT(NOW(),"hh:mm")');
  s.getFormat().getFont().setColor(CINZA);

  // filtros (listas escondidas em AA:AC)
  ws.getRange("AA1").setFormula('=VSTACK("Todos",SORT(UNIQUE(FILTER(tClientes[Negócio],tClientes[Negócio]<>"","(sem negócio)"))))');
  ws.getRange("AB1").setFormula('=VSTACK("Todos",SORT(UNIQUE(FILTER(tClientes[Gerente],tClientes[Gerente]<>"","(sem gerente)"))))');
  ws.getRange("AC1:AC4").setValues([["Todos"], ["Até 4h"], ["Acima de 4h"], ["Em diária (24h+)"]]);
  ws.getRange("AA:AC").setColumnHidden(true);

  const filtros: [string, string, string][] = [["B5", "C5", "=$AA$1#"], ["E5", "F5", "=$AB$1#"], ["H5", "I5", "=$AC$1:$AC$4"]];
  const rotulos = ["Negócio", "Gerente", "Tempo no cliente"];
  filtros.forEach((f, i) => {
    const r = ws.getRange(f[0]); r.setValue(rotulos[i] + ":"); r.getFormat().getFont().setBold(true); r.getFormat().getFont().setColor(NAVY);
    r.getFormat().setHorizontalAlignment(ExcelScript.HorizontalAlignment.right);
    const c = ws.getRange(f[1]); c.setValue("Todos");
    c.getDataValidation().setRule({ list: { inCellDropDown: true, source: f[2] } });
    c.getFormat().getFill().setColor("#FFF4CE"); c.getFormat().getFont().setBold(true);
  });
  ws.getRange("K5").setValue("◄ escolha nos campos amarelos");
  ws.getRange("K5").getFormat().getFont().setColor(CINZA); ws.getRange("K5").getFormat().getFont().setItalic(true);

  // indicadores (linha 7 rótulo, linha 8 valor) — seguem os filtros
  const kp: [string, string, string, string][] = [
    ["B7", "Viagens em andamento", '=COUNTIFS(tViagens[Viagem],"<>",tViagens[Finalizada em],"")', NAVY],
    ["D7", "Veículos no cliente", '=IF(ISNUMBER(INDEX($B$12#,1,8)),ROWS($B$12#),0)', NAVY],
    ["F7", "Acima de 4h", '=IF(D8>0,SUM(--(INDEX($B$12#,0,9)>=4/24)),0)', "#8A5A06"],
    ["H7", "Em diária (24h+)", '=IF(D8>0,SUM(--(INDEX($B$12#,0,9)>=1)),0)', "#B4362F"],
    ["J7", "Maior espera", '=IF(D8>0,MAX(INDEX($B$12#,0,9)),0)', NAVY]];
  kp.forEach(k => {
    const l = ws.getRange(k[0]); l.setValue(k[1]); l.getFormat().getFont().setColor(CINZA); l.getFormat().getFont().setSize(9); l.getFormat().getFont().setBold(true);
    const v = l.getOffsetRange(1, 0); v.setFormula(k[2]); v.getFormat().getFont().setSize(20); v.getFormat().getFont().setBold(true); v.getFormat().getFont().setColor(k[3]);
    v.getFormat().setHorizontalAlignment(ExcelScript.HorizontalAlignment.left);
    l.getResizedRange(1, 1).getFormat().getFill().setColor("#F4F6FA");
  });
  ws.getRange("J8").setNumberFormat('[h]"h"mm');

  // cabeçalho da lista
  const cab = ["Viagem", "Placa", "Transportadora", "Cliente", "Negócio", "Gerente", "Status", "Chegada", "Tempo no cliente", "Dias em diária"];
  const h = ws.getRange("B11:K11"); h.setValues([cab]);
  h.getFormat().getFill().setColor(NAVY); h.getFormat().getFont().setColor("#FFFFFF"); h.getFormat().getFont().setBold(true);

  // lista (uma fórmula só, que se espalha para baixo)
  ws.getRange("B12").setFormula(
    '=LET(ch,tClientes[Chegada],sa,tClientes[Saída],ng,tClientes[Negócio],gr,tClientes[Gerente],vg,tClientes[Viagem],' +
    'fn,$C$5,fg,$F$5,ft,$I$5,tp,NOW()-ch,' +
    'okT,IF(ft="Até 4h",tp<4/24,IF(ft="Acima de 4h",tp>=4/24,IF(ft="Em diária (24h+)",tp>=1,TRUE))),' +
    'm,ISNUMBER(ch)*(sa="")*IF(OR(fn="Todos",fn=""),1,ng=fn)*IF(OR(fg="Todos",fg=""),1,gr=fg)*okT,' +
    'IF(SUM(m)=0,"Nenhum veículo no cliente com esses filtros.",' +
    'LET(v,FILTER(vg,m),c,FILTER(ch,m),' +
    'SORTBY(HSTACK(v,XLOOKUP(v,tViagens[Viagem],tViagens[Placa],""),XLOOKUP(v,tViagens[Viagem],tViagens[Transportadora],""),' +
    'FILTER(tClientes[Cliente],m),FILTER(ng,m),FILTER(gr,m),XLOOKUP(v,tViagens[Viagem],tViagens[Status],""),c,NOW()-c,INT(NOW()-c)),c,1))))');
  ws.getRange("I12:I1500").setNumberFormat("dd/mm hh:mm");
  ws.getRange("J12:J1500").setNumberFormat('[h]"h"mm');
  ws.getRange("K12:K1500").setNumberFormat('0;-0;"–"');
  ws.getRange("K12:K1500").getFormat().setHorizontalAlignment(ExcelScript.HorizontalAlignment.center);

  // cores do tempo no cliente: verde até 4h, amarelo acima de 4h, vermelho em diária
  const tempo = ws.getRange("J12:J1500");
  tempo.getFormat().getFont().setColor("#107C41"); tempo.getFormat().getFont().setBold(true);
  const vermelho = tempo.addConditionalFormat(ExcelScript.ConditionalFormatType.cellValue).getCellValue();
  vermelho.setRule({ formula1: "=1", operator: ExcelScript.ConditionalCellValueOperator.greaterThanOrEqual });
  vermelho.getFormat().getFill().setColor("#FDE7E9"); vermelho.getFormat().getFont().setColor("#A4262C");
  const amarelo = tempo.addConditionalFormat(ExcelScript.ConditionalFormatType.cellValue).getCellValue();
  amarelo.setRule({ formula1: "=4/24", formula2: "=0.99999", operator: ExcelScript.ConditionalCellValueOperator.between });
  amarelo.getFormat().getFill().setColor("#FFF4CE"); amarelo.getFormat().getFont().setColor("#8A5A06");

  // linhas zebradas
  const zebra = ws.getRange("B12:K1500").addConditionalFormat(ExcelScript.ConditionalFormatType.custom).getCustom();
  zebra.getRule().setFormula('=AND($B12<>"",MOD(ROW(),2)=0)');
  zebra.getFormat().getFill().setColor("#F4F6FA");

  ws.getRange("B10").setValue("Mais antigo no cliente primeiro. Diária = cada 24 horas completas no cliente.");
  ws.getRange("B10").getFormat().getFont().setColor(CINZA); ws.getRange("B10").getFormat().getFont().setItalic(true);
  ws.getRange("A12").getFormat().setRowHeight(18);
  ws.getRange("C5").select();
  return "Aba Painel criada. Ela se atualiza sozinha a cada lançamento do suplemento.";
}
