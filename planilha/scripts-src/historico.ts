/* ===================== Atualizar histórico ===================== */
/** move para o HISTÓRICO as viagens finalizadas e devolve ao CONTROLE as marcadas com SIM em Reabrir.
 *  Viagem finalizada = todas as linhas com Saída válida (depois da Chegada) ou Status "Finalizada". */
function main(workbook: ExcelScript.Workbook): string {
  const wb = workbook;
  const tc = tabela(wb, "tControle"), th = tabela(wb, "tHistorico");
  conferirCabecalho(tc, COLS); conferirCabecalho(th, COLS.concat(HIST_EXTRA));
  const agora = agoraSerial(), nC = COLS.length;
  const iV = ci("Viagem"), iCh = ci("Chegada"), iSa = ci("Saída"), iSt = ci("Status"), iSeq = ci("Seq");
  const fmtDatas = (t: ExcelScript.Table, ini: number, qtd: number, extra: string[]) => {
    if (qtd <= 0) return; const corpo = t.getRangeBetweenHeaderAndTotal();
    DATAS.concat(extra).forEach(c => { const j = c === "Finalizada em" ? nC : ci(c); corpo.getCell(ini, j).getResizedRange(qtd - 1, 0).setNumberFormat(FMT_DT); });
  };

  /* 1) reabrir */
  const hv = valores(th), iRe = nC + 1;
  const reabrir = new Set<string>(); hv.forEach(r => { if (N(r[iRe]) === "SIM" && S(r[iV])) reabrir.add(N(r[iV])); });
  let nReab = 0;
  if (reabrir.size) {
    const idxH: number[] = [], volta: V[][] = [];
    const ultima = new Map<string, number>();
    hv.forEach((r, i) => { const v = N(r[iV]); if (!reabrir.has(v)) return; idxH.push(i);
      const sa = r[iSa]; if (typeof sa === "number") { const u = ultima.get(v); if (u === undefined || sa >= Number(hv[u][iSa])) ultima.set(v, i); } });
    idxH.forEach(i => { const r = hv[i].slice(0, nC);
      if (ultima.get(N(r[iV])) === i) { r[iSa] = ""; r[iSt] = "Aguardando descarga"; } else if (N(r[iSt]) === "FINALIZADA") r[iSt] = "";
      Object.keys(FORMULAS).forEach(c => { r[ci(c)] = ""; }); volta.push(r); });
    volta.sort((a, b) => S(a[iV]).localeCompare(S(b[iV])) || (Number(a[iSeq]) || 0) - (Number(b[iSeq]) || 0));
    const ini = anexar(tc, volta); formulasControle(tc, ini, volta.length);
    apagar(th, idxH); nReab = reabrir.size;
  }

  /* 2) arquivar finalizadas */
  const vs = valores(tc);
  const ok = new Map<string, boolean>();
  vs.forEach(r => { const v = N(r[iV]); if (!v) return;
    const ch = r[iCh], sa = r[iSa];
    const fim = (typeof ch === "number" && typeof sa === "number" && sa >= ch) || N(r[iSt]) === "FINALIZADA";
    ok.set(v, (ok.has(v) ? ok.get(v) === true : true) && fim); });
  const idxC: number[] = [], vai: V[][] = [];
  vs.forEach((r, i) => { if (ok.get(N(r[iV])) === true) { idxC.push(i); vai.push(r.slice(0, nC).concat([agora, ""])); } });
  if (vai.length) {
    const ini = anexar(th, vai); fmtDatas(th, ini, vai.length, ["Finalizada em"]);
    apagar(tc, idxC);
  }
  const nArq = new Set(vai.map(r => N(r[iV]))).size;

  montarResumo(wb);
  const msg = `Histórico: ${nArq} viagem(ns) finalizada(s) movida(s) para o HISTÓRICO` + (nReab ? `, ${nReab} reaberta(s) e devolvida(s) ao CONTROLE.` : ".");
  anotar(wb, "B4", msg);
  console.log(msg);
  return msg;
}
