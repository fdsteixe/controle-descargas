/* Lógica pura (sem tela): leitura da base Ravex por item → viagens e clientes */
const Logica = (() => {
  const norm = s => String(s ?? "").replace(/ /g," ").normalize("NFD").replace(/[̀-ͯ]/g,"").toUpperCase().trim();
  const MAPA = {viagem:["Identificador","Viagem"], cliente:["Cliente"], nf:["Número NF","NF","Nota fiscal"], item:["Código item","Cd Item"], placa:["Placa"], transp:["Transportadora"],
    supervisor:["Supervisor"], operador:["Operador"], peso:["Peso líquido","Peso"], inicio:["Início real","Início real da viagem"]};
  function achaCol(heads, alts){ const hn = {}; heads.forEach(h => { const k = norm(h); if (!(k in hn)) hn[k] = h; }); for (const a of alts) if (hn[norm(a)]) return hn[norm(a)]; return null; }
  const nfNum = x => { const n = Number(String(x).replace(/\D/g,"")); return isNaN(n) || String(x).replace(/\D/g,"") === "" ? null : n; };
  /** data vinda do SheetJS (Date) ou número de série do Excel → ms */
  const dataMs = x => x instanceof Date ? x.getTime() : (typeof x === "number" && x > 20000 ? (() => { const u = Math.round((x - 25569)*864e5); return u + new Date(u).getTimezoneOffset()*6e4; })() : "");

  /** linhas = array de objetos {cabeçalho: valor}. Devolve {ts, info, col} */
  function agruparBase(linhas){
    const heads = Object.keys(linhas[0] || {}), col = {}; Object.keys(MAPA).forEach(k => col[k] = achaCol(heads, MAPA[k]));
    const val = (l, k) => col[k] ? l[col[k]] : "";
    const T = {}, ordem = []; let semPlaca = 0;
    linhas.forEach(l => {
      const v = String(val(l,"viagem") ?? "").trim(), c = String(val(l,"cliente") ?? "").replace(/ /g," ").trim(); if (!v || !c) return;
      let t = T[v];
      if (!t) { t = T[v] = {viagem:v, placa:String(val(l,"placa") ?? "").trim().toUpperCase(), transp:String(val(l,"transp") ?? "").trim(), operador:String(val(l,"operador") ?? "").trim(),
        inicio: dataMs(val(l,"inicio")), nfs:new Set(), nfMin:null, nfMax:null, peso:0, cls:{}, ord:[]}; ordem.push(v); }
      const nf = String(val(l,"nf") ?? "").trim(), kgv = Number(val(l,"peso")) || 0; t.peso += kgv;
      if (nf) { t.nfs.add(nf); const n = nfNum(nf); if (n != null) { if (t.nfMin == null || n < t.nfMin.n) t.nfMin = {n, s:nf}; if (t.nfMax == null || n > t.nfMax.n) t.nfMax = {n, s:nf}; } }
      const ck = c.toUpperCase(); let q = t.cls[ck];
      if (!q) { q = t.cls[ck] = {cliente:c, seq:t.ord.length + 1, nfs:new Set(), peso:0, mx:-1, supervisor:"", item:"", pIt:{}, pSup:{}}; t.ord.push(ck); }
      q.peso += kgv; if (nf) q.nfs.add(nf);
      const it = String(val(l,"item") ?? "").trim(), sp = String(val(l,"supervisor") ?? "").trim();
      if (it) q.pIt[it] = (q.pIt[it] || 0) + kgv; if (sp) q.pSup[sp] = (q.pSup[sp] || 0) + kgv;
      if (kgv > q.mx) { q.mx = kgv; q.supervisor = String(val(l,"supervisor") ?? "").trim(); q.item = String(val(l,"item") ?? "").trim(); }
    });
    const ts = ordem.map(v => T[v]).map(t => { if (!t.placa) semPlaca++; return t; }).map(t => ({viagem:t.viagem, placa:t.placa, transp:t.transp, operador:t.operador, inicio:t.inicio,
      nf1: t.nfMin ? t.nfMin.s : "", nf2: t.nfMax ? t.nfMax.s : "", nfs:t.nfs.size, peso:Math.round(t.peso*100)/100,
      clientes: t.ord.map(k => { const q = t.cls[k]; return {cliente:q.cliente, seq:q.seq, nfs:q.nfs.size, peso:Math.round(q.peso*100)/100, supervisor:q.supervisor, item:q.item, pItens:Object.entries(q.pIt), pSups:Object.entries(q.pSup)}; })}));
    return {ts, info:{linhas:linhas.length, semPlaca}, col};
  }
  /** posição do nome achado na lista de sinônimos (0 = nome preferido) */
  function posCol(heads, alts){ const hn = new Set(heads.map(norm)); const i = alts.findIndex(a => hn.has(norm(a))); return i < 0 ? 99 : i; }
  /** escolhe a aba que melhor casa com as colunas do cadastro e devolve as linhas sem repetição */
  function linhasCadastro(abas, imp, tipo){
    const req = Object.keys(imp); let achou = null;
    for (const a of abas) { if (!a.linhas.length) continue; const heads = Object.keys(a.linhas[0]), col = {}; req.forEach(c => col[c] = achaCol(heads, imp[c]));
      if (!col[req[0]] || (req.length > 1 && !col[req[1]])) continue;
      const nota = req.reduce((s, c) => s + posCol(heads, imp[c]), 0);
      if (!achou || nota < achou.nota || (nota === achou.nota && a.linhas.length > achou.a.linhas.length)) achou = {a, col, nota}; }
    if (!achou) return {achou:null, rows:[]};
    const seen = new Set(); const rows = achou.a.linhas.map(l => { const o = {}; req.forEach(c => o[c] = achou.col[c] ? l[achou.col[c]] : ""); return o; })
      .filter(o => { const k = norm(o[req[0]]); if (!k || seen.has(k) || (req.length > 1 && tipo !== "veic" && tipo !== "item" && !String(o[req[1]] ?? "").trim())) return false; seen.add(k); return true; });
    return {achou, rows};
  }
  /** aba da base Ravex: a que tem Identificador e Cliente e o maior número das outras colunas */
  function abaBase(abas){
    let best = null;
    for (const a of abas) { if (!a.linhas.length) continue; const heads = Object.keys(a.linhas[0]);
      if (!achaCol(heads, MAPA.viagem) || !achaCol(heads, MAPA.cliente)) continue;
      const n = Object.keys(MAPA).filter(k => achaCol(heads, MAPA[k])).length, nota = Object.keys(MAPA).reduce((s, k) => s + posCol(heads, MAPA[k]), 0);
      if (!best || n > best.n || (n === best.n && nota < best.nota)) best = {a, n, nota}; }
    return best && best.a;
  }
  return {MAPA, achaCol, agruparBase, norm, linhasCadastro, abaBase};
})();
if (typeof module !== "undefined") module.exports = {Logica};
