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
