/* Controle de Descargas — Importar Ravex. Copie TUDO e cole em Automatizar → Novo Script. Gerado por gerar_scripts.py. */
/* ===================== Importar Ravex ===================== */
/** cola a base Ravex na aba BASE (linha 1 = cabeçalho) e rode este script */
const MAPA: { [k: string]: string[] } = {
  viagem: ["Identificador", "Viagem"], cliente: ["Cliente"], nf: ["Número NF", "NF", "Nota fiscal"], item: ["Código item", "Cd Item"],
  placa: ["Placa"], transp: ["Transportadora"], supervisor: ["Supervisor"], operador: ["Operador"], peso: ["Peso líquido", "Peso"],
  inicio: ["Início real", "Início real da viagem"] };

/** "12/12/2025 08:30" ou número do Excel → número do Excel ("" se não der) */
function dataSerial(x: V): V {
  if (typeof x === "number") return x > 20000 ? x : "";
  const m = S(x).match(/^(\d{1,2})\/(\d{1,2})\/(\d{2,4})(?:\s+(\d{1,2}):(\d{2})(?::(\d{2}))?)?/);
  if (!m) return "";
  const a = Number(m[3]) < 100 ? 2000 + Number(m[3]) : Number(m[3]);
  const ms = Date.UTC(a, Number(m[2]) - 1, Number(m[1]), Number(m[4] || 0), Number(m[5] || 0), Number(m[6] || 0));
  return ms / 864e5 + 25569;
}
function nfNum(x: string): number { const d = x.replace(/\D/g, ""); return d === "" ? NaN : Number(d); }
function maior(m: Map<string, number>): string { let k = "", v = -Infinity; m.forEach((p, n) => { if (p > v) { v = p; k = n; } }); return k; }
function somar(m: Map<string, number>, k: string, kg: number): void { if (k) m.set(k, (m.get(k) || 0) + kg); }

interface Cli { cliente: string; nfs: Set<string>; peso: number; mx: number; sup: string; item: string; pNeg: Map<string, number>; pGer: Map<string, number>; }
interface Via { viagem: string; placa: string; transp: string; operador: string; inicio: V; nfs: Set<string>; nfMin: string; nfMax: string; peso: number;
  cls: Map<string, Cli>; pNeg: Map<string, number>; pGer: Map<string, number>; }

/* ===================== comum (Controle de Descargas) ===================== */
type V = string | number | boolean;
const COLS: string[] = ["Viagem", "Seq", "Cliente", "Operador", "Placa", "Tipo veículo", "Transportadora", "Chegada", "Saída", "Status", "Situação", "Tempo no cliente", "Obs", "Negócio resumo", "Gerente resumo", "Diretor", "Negócio do cliente", "Gerente do cliente", "Supervisor", "NF primeira", "NF última", "Qtd NFs", "Peso líquido", "Início real", "Alerta cadastro", "Horas no cliente", "Diárias", "Conta no resumo", "Dias", "Chave", "Item principal", "Atualizado em"];
const FORMULAS: { [col: string]: string } = {
 "Tipo veículo": "=IF([@[Placa]]=\"\",\"\",IFERROR(INDEX(tCadVeiculos[Tipo],MATCH([@[Placa]],tCadVeiculos[Placa],0))&\"\",IFERROR(INDEX(tPlacas[Tipo],MATCH([@[Placa]],tPlacas[Placa],0))&\"\",\"PLACA SEM CADASTRO\")))",
 "Situação": "=IF(AND([@[Chegada]]<>\"\",NOT(ISNUMBER([@[Chegada]]))),\"⚠ Chegada inválida\",IF(AND([@[Saída]]<>\"\",NOT(ISNUMBER([@[Saída]]))),\"⚠ Saída inválida\",IF(AND([@[Saída]]<>\"\",[@[Chegada]]=\"\"),\"⚠ Saída sem chegada\",IF(AND([@[Saída]]<>\"\",[@[Saída]]<[@[Chegada]]),\"⚠ Saída antes da chegada\",IF(OR([@[Chegada]]>NOW()+0.01,[@[Saída]]>NOW()+0.01),\"⚠ Horário futuro\",IF([@[Saída]]<>\"\",\"Entregue\",IF([@[Chegada]]<>\"\",\"Aguardando\",\"A chegar\")))))))",
 "Tempo no cliente": "=IF([@[Horas no cliente]]=\"\",\"\",INT([@[Horas no cliente]]/24)&\"d \"&INT(MOD([@[Horas no cliente]],24))&\"h\"&RIGHT(\"0\"&INT(MOD([@[Horas no cliente]]*60,60)),2))",
 "Diretor": "=IFERROR(IF(INDEX(tNegocios[Diretor fixo],MATCH([@[Negócio resumo]],tNegocios[Negócio],0))&\"\"<>\"\",INDEX(tNegocios[Diretor fixo],MATCH([@[Negócio resumo]],tNegocios[Negócio],0)),1/0),IFERROR(IF(INDEX(tCadGerentes[Diretor],MATCH([@[Gerente resumo]],tCadGerentes[Gerente],0))&\"\"<>\"\",INDEX(tCadGerentes[Diretor],MATCH([@[Gerente resumo]],tCadGerentes[Gerente],0)),1/0),IFERROR(INDEX(tDiretores[Diretor],MATCH([@[Gerente resumo]],tDiretores[Gerente],0))&\"\",\"SEM DIRETOR\")))",
 "Alerta cadastro": "=TRIM(IF([@[Placa]]=\"\",\"Sem placa\",IF(COUNTIF(tPlacas[Placa],[@[Placa]])+COUNTIF(tCadVeiculos[Placa],[@[Placa]])=0,\"Placa sem cadastro\",\"\"))&\" \"&IF([@[Transportadora]]=\"\",\"Sem transportadora\",IF(COUNTIF(tTransp[Transportadora],[@[Transportadora]])+COUNTIF(tCadTransportadoras[Transportadora],[@[Transportadora]])=0,\"Transportadora sem cadastro\",\"\")))",
 "Horas no cliente": "=IF(AND(ISNUMBER([@[Chegada]]),OR([@[Saída]]=\"\",AND(ISNUMBER([@[Saída]]),[@[Saída]]>=[@[Chegada]]))),(IF(ISNUMBER([@[Saída]]),[@[Saída]],NOW())-[@[Chegada]])*24,\"\")",
 "Diárias": "=IF([@[Horas no cliente]]=\"\",\"\",INT([@[Horas no cliente]]/24))",
 "Conta no resumo": "=IF(AND(ISNUMBER([@[Chegada]]),[@[Saída]]=\"\"),IF(COUNTIFS(tControle[Viagem],[@[Viagem]],tControle[Saída],\"\",tControle[Chegada],\"<\"&[@[Chegada]])+COUNTIFS(tControle[Viagem],[@[Viagem]],tControle[Saída],\"\",tControle[Chegada],[@[Chegada]],tControle[Seq],\"<\"&[@[Seq]])=0,1,0),0)",
 "Dias": "=IF([@[Conta no resumo]]=1,MIN(6,INT([@[Horas no cliente]]/24)),\"\")"
};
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

function main(workbook: ExcelScript.Workbook): string {
  const wb = workbook;
  const tc = tabela(wb, "tControle"), th = tabela(wb, "tHistorico");
  conferirCabecalho(tc, COLS); conferirCabecalho(th, COLS.concat(HIST_EXTRA));
  const ws = wb.getWorksheet("BASE"); if (!ws) throw new Error("Aba BASE não encontrada");
  const u = ws.getUsedRange(true);
  if (!u || u.getRowCount() < 2) { anotar(wb, "B3", "Nada importado: cole a base Ravex na aba BASE (célula A1, com o cabeçalho)."); return "BASE vazia"; }
  const nr = u.getRowCount(), heads = u.getRow(0).getValues()[0].map(h => NA(h));
  const col: { [k: string]: V[][] } = {};
  Object.keys(MAPA).forEach(k => {
    let j = -1; for (const a of MAPA[k]) { j = heads.indexOf(NA(a)); if (j >= 0) break; }
    col[k] = j < 0 ? [] : u.getCell(1, j).getResizedRange(nr - 2, 0).getValues();
  });
  if (!col.viagem.length || !col.cliente.length) throw new Error("A aba BASE precisa ter as colunas Identificador e Cliente na linha 1.");
  const val = (k: string, i: number): V => col[k].length ? col[k][i][0] : "";

  /* mapas: complemento (CADASTROS) vale mais que a aba-base */
  const mIt = mapa(juntar(lerCad(wb, "tCadItens", 3).map(r => [r[0], r[2]]), lerAba(wb, "BASE ITENS", [["Cd Item", "Código item"], ["NEGOCIO AGRUP", "Negócio"]]), 2), 1);
  const mSup = mapa(juntar(lerCad(wb, "tCadSupervisores", 2), lerAba(wb, "ESTRUTURA COMERCIAL", [["NM_SUPERVISOR", "Supervisor"], ["NM_TATICO", "Gerente"]]), 2), 1);
  const mVei = new Map<string, string[]>(); veiculos(wb).forEach(r => mVei.set(N(r[0]), r));

  /* agrupa a base por viagem e cliente */
  const vias = new Map<string, Via>(); let linhas = 0;
  for (let i = 0; i < nr - 1; i++) {
    const v = S(val("viagem", i)), c = S(val("cliente", i)); if (!v || !c) continue; linhas++;
    let t = vias.get(v);
    if (!t) { t = { viagem: v, placa: N(val("placa", i)), transp: S(val("transp", i)), operador: S(val("operador", i)), inicio: dataSerial(val("inicio", i)),
      nfs: new Set<string>(), nfMin: "", nfMax: "", peso: 0, cls: new Map<string, Cli>(), pNeg: new Map<string, number>(), pGer: new Map<string, number>() }; vias.set(v, t); }
    const nf = S(val("nf", i)), kg = Number(val("peso", i)) || 0, it = S(val("item", i)), sp = S(val("supervisor", i));
    t.peso += kg;
    if (!t.placa) t.placa = N(val("placa", i)); if (!t.transp) t.transp = S(val("transp", i)); if (!t.operador) t.operador = S(val("operador", i));
    if (nf) { t.nfs.add(nf); const n = nfNum(nf);
      if (!isNaN(n)) { if (!t.nfMin || n < nfNum(t.nfMin)) t.nfMin = nf; if (!t.nfMax || n > nfNum(t.nfMax)) t.nfMax = nf; } }
    const ck = N(c); let q = t.cls.get(ck);
    if (!q) { q = { cliente: c, nfs: new Set<string>(), peso: 0, mx: -1, sup: "", item: "", pNeg: new Map<string, number>(), pGer: new Map<string, number>() }; t.cls.set(ck, q); }
    q.peso += kg; if (nf) q.nfs.add(nf);
    if (kg > q.mx) { q.mx = kg; q.sup = sp; q.item = it; }
    const ng = mIt.get(N(it)) || "", gr = mSup.get(N(sp)) || "";
    somar(q.pNeg, ng, kg); somar(q.pGer, gr, kg); somar(t.pNeg, ng, kg); somar(t.pGer, gr, kg);
  }

  /* o que já existe */
  const hist = new Set<string>(); const hv = valores(th); hv.forEach(r => { if (S(r[0])) hist.add(N(r[0])); });
  const vs = valores(tc), iCh = ci("Chave"), iV = ci("Viagem"), iSeq = ci("Seq");
  const porChave = new Map<string, number>(), maxSeq = new Map<string, number>(), naTabela = new Set<string>();
  vs.forEach((r, i) => { const k = N(r[iCh]); if (k) porChave.set(k, i); const v = N(r[iV]); if (v) { naTabela.add(v); maxSeq.set(v, Math.max(maxSeq.get(v) || 0, Number(r[iSeq]) || 0)); } });

  const agora = agoraSerial(), novas: V[][] = [];
  const o = { viagensNovas: 0, linhasNovas: 0, atualizadas: 0, jaNoHistorico: 0, semNegocio: 0, semGerente: 0 };
  const nCols = COLS.length;
  const alterar = (r: V[], nome: string, v: V) => { r[ci(nome)] = v; };
  const vazioSe = (r: V[], nome: string, v: V) => { if (S(r[ci(nome)]) === "" && S(v) !== "") r[ci(nome)] = v; };
  const mudou = new Set<number>();
  vias.forEach(t => {
    const vk = N(t.viagem);
    if (hist.has(vk) && !naTabela.has(vk)) { o.jaNoHistorico++; return; }
    const vi = t.placa ? mVei.get(N(t.placa)) : undefined;
    const transp = (vi && vi[2]) || t.transp;
    const negP = maior(t.pNeg), gerP = maior(t.pGer);
    if (!naTabela.has(vk)) o.viagensNovas++;
    let seq = maxSeq.get(vk) || 0;
    t.cls.forEach(q => {
      const negC = maior(q.pNeg), gerC = maior(q.pGer);
      if (!negC) o.semNegocio++; if (!gerC) o.semGerente++;
      const chave = t.viagem + "|" + q.cliente.toUpperCase();
      const idx = porChave.get(N(chave));
      const r: V[] = idx !== undefined ? vs[idx] : new Array<V>(nCols).fill("");
      if (idx === undefined) {
        seq++; o.linhasNovas++;
        alterar(r, "Viagem", t.viagem); alterar(r, "Seq", seq); alterar(r, "Cliente", q.cliente); alterar(r, "Status", "Em rota"); alterar(r, "Chave", chave);
      } else { o.atualizadas++; mudou.add(idx); }
      alterar(r, "Operador", t.operador);
      vazioSe(r, "Placa", t.placa); vazioSe(r, "Transportadora", transp); vazioSe(r, "Negócio resumo", negP); vazioSe(r, "Gerente resumo", gerP);
      alterar(r, "Negócio do cliente", negC); alterar(r, "Gerente do cliente", gerC); alterar(r, "Supervisor", q.sup);
      alterar(r, "NF primeira", t.nfMin); alterar(r, "NF última", t.nfMax); alterar(r, "Qtd NFs", t.nfs.size); alterar(r, "Peso líquido", Math.round(t.peso * 100) / 100);
      if (S(t.inicio) !== "") alterar(r, "Início real", t.inicio);
      alterar(r, "Item principal", q.item); alterar(r, "Atualizado em", agora);
      if (idx === undefined) novas.push(r);
    });
  });

  /* grava as linhas atualizadas só nas colunas que a importação controla (não mexe em Chegada, Saída, Status, Obs) */
  if (mudou.size) {
    const corpo = tc.getRangeBetweenHeaderAndTotal(), n = vs.length;
    const blocos: string[][] = [["Operador", "Placa"], ["Transportadora"], ["Negócio resumo", "Gerente resumo"],
      ["Negócio do cliente", "Gerente do cliente", "Supervisor", "NF primeira", "NF última", "Qtd NFs", "Peso líquido", "Início real"], ["Item principal", "Atualizado em"]];
    blocos.forEach(b => { const j = ci(b[0]); corpo.getCell(0, j).getResizedRange(n - 1, b.length - 1).setValues(vs.map(r => r.slice(j, j + b.length))); });
  }
  /* linhas novas: valores + fórmulas */
  if (novas.length) {
    novas.forEach(r => Object.keys(FORMULAS).forEach(c => { r[ci(c)] = ""; }));
    const ini = anexar(tc, novas);
    formulasControle(tc, ini, novas.length);
  }

  atualizarListas(wb);
  montarResumo(wb);
  ws.getRange().clear(ExcelScript.ClearApplyTo.contents);
  ws.getRange("A1").setValue(`Base importada em ${new Date(Date.now() - 3 * 3600e3).toISOString().slice(0, 16).replace("T", " ")}. Para a próxima importação, cole a base Ravex aqui (célula A1, com o cabeçalho) e rode Importar Ravex.`);
  const msg = `Importação: ${linhas} linhas da base, ${vias.size} viagens. Novas viagens: ${o.viagensNovas}, linhas novas: ${o.linhasNovas}, atualizadas: ${o.atualizadas}, já no histórico: ${o.jaNoHistorico}.`
    + (o.semNegocio ? ` ${o.semNegocio} cliente(s) sem negócio (item sem cadastro).` : "") + (o.semGerente ? ` ${o.semGerente} cliente(s) sem gerente (supervisor sem cadastro).` : "");
  anotar(wb, "B3", msg);
  console.log(msg);
  return msg;
}
