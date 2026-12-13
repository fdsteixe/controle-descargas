/* ===================== comum (Controle de Descargas) ===================== */
type V = string | number | boolean;
const COLS: string[] = __COLS__;
const FORMULAS: { [col: string]: string } = __FORMULAS__;
const HIST_EXTRA: string[] = ["Finalizada em", "Reabrir"];
const DIAS: string[] = ["0 DIA", "1 DIA", "2 DIAS", "3 DIAS", "4 DIAS", "5 DIAS", "6+ DIAS"];
const FMT_DT = "dd/mm/yyyy hh:mm";
const DATAS: string[] = ["Chegada", "Saída", "Início real", "Atualizado em"];

function S(x: V | undefined | null): string { return x === undefined || x === null ? "" : String(x).replace(/ /g, " ").trim(); }
function N(x: V | undefined | null): string { return S(x).toUpperCase(); }
function NA(x: V | undefined | null): string { return N(x).normalize("NFD").replace(/[̀-ͯ]/g, ""); }
function ci(nome: string): number { const i = COLS.indexOf(nome); if (i < 0) throw new Error("Coluna não encontrada: " + nome); return i; }
/** data/hora de agora como número do Excel, no horário de Brasília (o Power Automate roda em UTC) */
function agoraSerial(): number { return (Date.now() - 3 * 3600e3) / 864e5 + 25569; }
function uniq(a: string[]): string[] { const vis = new Set<string>(); const out: string[] = []; a.forEach(x => { const k = N(x); if (x && !vis.has(k)) { vis.add(k); out.push(x); } }); return out; }

function tabela(wb: ExcelScript.Workbook, nome: string): ExcelScript.Table {
  const t = wb.getTable(nome); if (!t) throw new Error(`Tabela ${nome} não encontrada. Não renomeie abas nem tabelas.`); return t;
}
/** linhas da tabela (inclui linhas vazias para manter o índice) */
function valores(t: ExcelScript.Table): V[][] { return t.getRangeBetweenHeaderAndTotal().getValues(); }
function conferirCabecalho(t: ExcelScript.Table, cols: string[]): void {
  const h = t.getHeaderRowRange().getValues()[0].map(x => S(x));
  cols.forEach((c, i) => { if (h[i] !== c) throw new Error(`A coluna ${i + 1} da tabela ${t.getName()} deveria ser "${c}" e está "${h[i]}". Não renomeie nem mova colunas.`); });
}
function linhaVazia(r: V[]): boolean { return r.every(x => S(x) === ""); }

/** acrescenta linhas no fim da tabela; usa a 1ª linha se a tabela só tiver uma linha e ela estiver sem a 1ª coluna. Devolve o índice da 1ª linha gravada */
function anexar(t: ExcelScript.Table, linhas: V[][]): number {
  if (!linhas.length) return -1;
  const n = t.getRowCount(), corpo = t.getRangeBetweenHeaderAndTotal();
  let ini = n, resto = linhas;
  if (n === 1 && S(corpo.getValues()[0][0]) === "") { corpo.getRow(0).setValues([linhas[0]]); resto = linhas.slice(1); ini = 0; }
  for (let s = 0; s < resto.length; s += 500) t.addRows(-1, resto.slice(s, s + 500));
  return ini;
}
/** grava as fórmulas e o formato de data nas linhas [ini, ini+qtd) da tControle */
function formulasControle(t: ExcelScript.Table, ini: number, qtd: number): void {
  if (qtd <= 0) return;
  const corpo = t.getRangeBetweenHeaderAndTotal();
  Object.keys(FORMULAS).forEach(c => {
    const f: string[][] = []; for (let i = 0; i < qtd; i++) f.push([FORMULAS[c]]);
    corpo.getCell(ini, ci(c)).getResizedRange(qtd - 1, 0).setFormulas(f);
  });
  DATAS.forEach(c => corpo.getCell(ini, ci(c)).getResizedRange(qtd - 1, 0).setNumberFormat(FMT_DT));
}
/** apaga linhas (índices do corpo), de baixo para cima, em blocos seguidos. Se for apagar todas, deixa a 1ª vazia. */
function apagar(t: ExcelScript.Table, idx: number[]): void {
  const u = Array.from(new Set(idx)).sort((a, b) => b - a); if (!u.length) return;
  const total = t.getRowCount(), todas = u.length >= total;
  let i = 0;
  while (i < u.length) {
    let j = i; while (j + 1 < u.length && u[j + 1] === u[j] - 1) j++;
    let ini = u[j], qtd = j - i + 1;
    if (todas && ini === 0) { t.getRangeBetweenHeaderAndTotal().getRow(0).clear(ExcelScript.ClearApplyTo.contents); ini = 1; qtd -= 1; }
    if (qtd > 0) t.deleteRowsAt(ini, qtd);
    i = j + 1;
  }
}
/** substitui todo o conteúdo de uma tabela simples (sem fórmulas) */
function substituir(t: ExcelScript.Table, linhas: V[][]): void {
  const n = t.getRowCount(); if (n > 1) t.deleteRowsAt(1, n - 1);
  t.getRangeBetweenHeaderAndTotal().getRow(0).clear(ExcelScript.ClearApplyTo.contents);
  anexar(t, linhas);
}

/* ---------- abas-base + complementos (CADASTROS) ---------- */
function lerAba(wb: ExcelScript.Workbook, aba: string, alts: string[][]): string[][] {
  const ws = wb.getWorksheet(aba); if (!ws) return [];
  const u = ws.getUsedRange(true); if (!u) return [];
  const nr = u.getRowCount(), heads = u.getRow(0).getValues()[0].map(h => NA(h));
  const js = alts.map(a => { for (const x of a) { const j = heads.indexOf(NA(x)); if (j >= 0) return j; } return -1; });
  if (js[0] < 0 || nr < 2) return [];
  const cols: V[][][] = js.map(j => j < 0 ? [] : u.getCell(1, j).getResizedRange(nr - 2, 0).getValues());
  const out: string[][] = [];
  for (let i = 0; i < nr - 1; i++) { const r = js.map((j, k) => j < 0 ? "" : S(cols[k][i][0])); if (r[0]) out.push(r); }
  return out;
}
function lerCad(wb: ExcelScript.Workbook, nome: string, nc: number): string[][] {
  return valores(tabela(wb, nome)).map(r => r.slice(0, nc).map(x => S(x))).filter(r => r[0] !== "");
}
/** complemento (prioridade) + aba-base, sem repetir chave; campo vazio do complemento usa o da base */
function juntar(cad: string[][], base: string[][], nc: number): string[][] {
  const bm = new Map<string, string[]>(); base.forEach(r => { const k = N(r[0]); if (k && !bm.has(k)) bm.set(k, r); });
  const vis = new Set<string>(), out: string[][] = [];
  cad.forEach(r => { const k = N(r[0]); if (!k || vis.has(k)) return; vis.add(k); const b = bm.get(k) || [];
    const x: string[] = []; for (let j = 0; j < nc; j++) x.push(S(r[j]) || S(b[j])); out.push(x); });
  base.forEach(r => { const k = N(r[0]); if (!k || vis.has(k)) return; vis.add(k); const x: string[] = []; for (let j = 0; j < nc; j++) x.push(S(r[j])); out.push(x); });
  return out;
}
function mapa(rows: string[][], iV: number): Map<string, string> { const m = new Map<string, string>(); rows.forEach(r => m.set(N(r[0]), r[iV])); return m; }
function veiculos(wb: ExcelScript.Workbook): string[][] {
  return juntar(lerCad(wb, "tCadVeiculos", 3), lerAba(wb, "BASE VEÍCULOS", [["PLACA", "Placa"], ["TIPOVEÍCULO", "TIPO VEÍCULO", "Tipo veículo", "Tipo"], ["TRANSPORTADOR", "Transportadora"]]).map(r => [r[0].toUpperCase(), r[1], r[2]]), 3);
}
function diretores(wb: ExcelScript.Workbook): string[][] {
  return juntar(lerCad(wb, "tCadGerentes", 2), lerAba(wb, "ESTRUTURA COMERCIAL", [["GERENTE"], ["DIRETOR"]]), 2);
}
/** reconstrói a aba LISTAS (placas, transportadoras, gerente → diretor) */
function atualizarListas(wb: ExcelScript.Workbook): void {
  const vei = veiculos(wb);
  substituir(tabela(wb, "tPlacas"), vei);
  const tr = uniq(vei.map(r => r[2]).concat(lerCad(wb, "tCadTransportadoras", 1).map(r => r[0]))).sort((a, b) => a.localeCompare(b));
  substituir(tabela(wb, "tTransp"), tr.map(x => [x]));
  substituir(tabela(wb, "tDiretores"), diretores(wb));
}

/* ---------- RESUMO (fórmulas ao vivo; o script só monta as linhas) ---------- */
function fResumo(tipo: string, linha: number, k: string): string {
  const T = "tControle";
  const filt = tipo === "neg" ? `,${T}[Negócio resumo],$A${linha}` : tipo === "dir" ? `,${T}[Negócio resumo],$A${linha},${T}[Diretor],$B${linha}`
    : tipo === "ger" ? `,${T}[Negócio resumo],$A${linha},${T}[Gerente resumo],$B${linha}` : "";
  if (k === "tot") return `=COUNTIFS(${T}[Conta no resumo],1${filt})`;
  if (k === "max") return `=MAXIFS(${T}[Horas no cliente],${T}[Conta no resumo],1${filt})`;
  return `=COUNTIFS(${T}[Conta no resumo],1${filt},${T}[Dias],${k})`;
}
function montarResumo(wb: ExcelScript.Workbook): void {
  const ws = wb.getWorksheet("RESUMO"); if (!ws) throw new Error("Aba RESUMO não encontrada");
  const vs = valores(tabela(wb, "tControle")).filter(r => S(r[ci("Chave")]) !== "");
  const iN = ci("Negócio resumo"), iG = ci("Gerente resumo"), iD = ci("Diretor");
  const neg = (r: V[]) => S(r[iN]) || "SEM NEGÓCIO";
  const ord = (a: string[], b: string[]) => a[0].localeCompare(b[0]) || a[1].localeCompare(b[1]);
  const pares = (f: (r: V[]) => string): string[][] => { const m = new Map<string, string[]>(); vs.forEach(r => { const p = [neg(r), f(r)]; m.set(N(p[0]) + "|" + N(p[1]), p); }); return Array.from(m.values()).sort((a, b) => ord(a, b)); };
  const grupos: { [k: string]: string[][] } = {
    neg: uniq(vs.map(r => neg(r))).sort((a, b) => a.localeCompare(b)).map(n => [n, ""]),
    dir: pares(r => S(r[iD]) || "SEM DIRETOR"), ger: pares(r => S(r[iG]) || "SEM GERENTE") };
  const u = ws.getUsedRange(); if (u) u.clear(ExcelScript.ClearApplyTo.all);
  ws.getRange("A1").setValue("PENDENTES DE DESCARGA");
  ws.getRange("A1").getFormat().getFont().setBold(true); ws.getRange("A1").getFormat().getFont().setSize(16); ws.getRange("A1").getFormat().getFont().setColor("#1B2952");
  ws.getRange("A2").setValue("Veículos aguardando descarga agora (atualiza sozinho). Cada veículo conta 1 vez: cliente com a espera mais antiga, no negócio e gerente de maior peso da carga. 0 DIA = menos de 24h.");
  let r = 4;
  const blocos: string[][] = [["neg", "TOTAL POR NEGÓCIO", ""], ["dir", "POR DIRETOR", "DIRETOR"], ["ger", "POR GERENTE", "GERENTE"]];
  blocos.forEach(([tipo, tit, rot2]) => {
    const t = ws.getRange(`A${r}:K${r}`); t.getCell(0, 0).setValue(tit); t.getFormat().getFill().setColor("#404040"); t.getFormat().getFont().setColor("#FFFFFF"); t.getFormat().getFont().setBold(true); r++;
    const h = ws.getRange(`A${r}:K${r}`); h.setValues([["NEGÓCIO", rot2].concat(DIAS, ["Total", "Maior espera"])]);
    h.getFormat().getFill().setColor("#404040"); h.getFormat().getFont().setColor("#FFFFFF"); h.getFormat().getFont().setBold(true); r++;
    const itens = grupos[tipo].concat(tipo === "neg" ? [["__tot", ""]] : []);
    const ini = r;
    itens.forEach(([n, nome]) => {
      const tt = n === "__tot" ? "tot" : tipo;
      ws.getRange(`A${r}:B${r}`).setValues([[n === "__tot" ? "Total Geral" : n, nome]]);
      const f: string[] = []; for (let k = 0; k < 7; k++) f.push(fResumo(tt, r, String(k)));
      f.push(fResumo(tt, r, "tot"));
      f.push(`=IF(N(L${r})=0,"",INT(L${r}/24)&"d "&INT(MOD(L${r},24))&"h"&RIGHT("0"&INT(MOD(L${r}*60,60)),2))`);
      f.push(fResumo(tt, r, "max"));
      ws.getRange(`C${r}:L${r}`).setFormulas([f]);
      if (n === "__tot") { const g = ws.getRange(`A${r}:K${r}`); g.getFormat().getFill().setColor("#404040"); g.getFormat().getFont().setColor("#FFFFFF"); g.getFormat().getFont().setBold(true); }
      r++;
    });
    if (r > ini) { ws.getRange(`C${ini}:J${r - 1}`).setNumberFormat("0;-0;;@"); ws.getRange(`D${ini}:I${r - 1}`).getFormat().getFont().setColor("#C00000");
      ws.getRange(`C${ini}:K${r - 1}`).getFormat().setHorizontalAlignment(ExcelScript.HorizontalAlignment.center); }
    r++;
  });
  ws.getRange("A:A").getFormat().setColumnWidth(110); ws.getRange("B:B").getFormat().setColumnWidth(230); ws.getRange("C:J").getFormat().setColumnWidth(58); ws.getRange("K:K").getFormat().setColumnWidth(90);
  ws.getRange("L:L").setColumnHidden(true);
}
function anotar(wb: ExcelScript.Workbook, celula: string, msg: string): void {
  const c = wb.getWorksheet("CONFIG"); if (!c) return;
  c.getRange(celula).setValue(agoraSerial()); c.getRange(celula).setNumberFormat(FMT_DT);
  c.getRange("B5").setValue(msg);
}
