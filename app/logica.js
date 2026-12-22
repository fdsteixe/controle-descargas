/* Lógica pura (sem tela): leitura da base Ravex por item → viagens e clientes */
const Logica = (() => {
  const norm = s => String(s ?? "").replace(/ /g," ").normalize("NFD").replace(/[̀-ͯ]/g,"").toUpperCase().replace(/\s+/g," ").trim();
  const MAPA = {viagem:["Identificador","Viagem"], cliente:["Cliente"], nf:["Número NF","NF","Nota fiscal"], item:["Código item","Cd Item"], placa:["Placa"], transp:["Transportadora"],
    supervisor:["Supervisor"], operador:["Operador"], peso:["Peso líquido","Peso total liquido","Peso total líquido","Peso liquido total","Peso"], inicio:["Início real","Início real da viagem"],
    bairro:["Bairro","Bairro entrega","Bairro cliente"]};
  function achaCol(heads, alts){ const hn = {}; heads.forEach(h => { const k = norm(h); if (!(k in hn)) hn[k] = h; }); for (const a of alts) if (hn[norm(a)]) return hn[norm(a)]; return null; }
  const nfNum = x => { const n = Number(String(x).replace(/\D/g,"")); return isNaN(n) || String(x).replace(/\D/g,"") === "" ? null : n; };
  /** número da base: aceita 1270.08, "1270,080", "1.270,080" (CSV/XLS da base Ravex vêm com vírgula decimal) */
  const num = x => { if (typeof x === "number") return isFinite(x) ? x : 0; let t = String(x ?? "").replace(/[\s\u00A0]/g, ""); if (!t) return 0;
    if (t.includes(",")) t = t.replace(/\./g, "").replace(",", "."); const n = Number(t); return isNaN(n) ? 0 : n; };
  /** data vinda do SheetJS (Date), número de série do Excel ou texto "dd/mm/aaaa hh:mm[:ss]" → ms */
  const dataMs = x => { if (x instanceof Date) return x.getTime();
    if (typeof x === "number") return x > 20000 ? (() => { const u = Math.round((x - 25569)*864e5); return u + new Date(u).getTimezoneOffset()*6e4; })() : "";
    const m = /^(\d{1,2})\/(\d{1,2})\/(\d{2,4})(?:[ T]+(\d{1,2}):(\d{2})(?::(\d{2}))?)?/.exec(String(x ?? "").trim()); if (!m) return "";
    const a = +m[3] < 100 ? 2000 + +m[3] : +m[3]; return new Date(a, +m[2] - 1, +m[1], +(m[4] || 0), +(m[5] || 0), +(m[6] || 0)).getTime(); };
  /** chave da entrega: mesmo cliente + mesmo bairro = 1 entrega (sem acento, espaço duplo ou pontuação) */
  const chaveCli = (c, b) => { const f = s => norm(s).replace(/[^A-Z0-9 ]/g, " ").replace(/\s+/g, " ").trim(); return f(c) + (f(b) ? " | " + f(b) : ""); };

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
      const nf = String(val(l,"nf") ?? "").trim(), kgv = num(val(l,"peso")); t.peso += kgv;
      if (nf) { t.nfs.add(nf); const n = nfNum(nf); if (n != null) { if (t.nfMin == null || n < t.nfMin.n) t.nfMin = {n, s:nf}; if (t.nfMax == null || n > t.nfMax.n) t.nfMax = {n, s:nf}; } }
      const br = String(val(l,"bairro") ?? "").replace(/\s+/g," ").trim(), ck = chaveCli(c, br); let q = t.cls[ck];
      if (!q) { q = t.cls[ck] = {cliente:c.replace(/\s+/g," "), bairro:br, chave:ck, seq:t.ord.length + 1, nfs:new Set(), peso:0, mx:-1, supervisor:"", item:"", pIt:{}, pSup:{}}; t.ord.push(ck); }
      q.peso += kgv; if (nf) q.nfs.add(nf);
      const it = String(val(l,"item") ?? "").trim(), sp = String(val(l,"supervisor") ?? "").trim();
      if (it) q.pIt[it] = (q.pIt[it] || 0) + kgv; if (sp) q.pSup[sp] = (q.pSup[sp] || 0) + kgv;
      if (kgv > q.mx) { q.mx = kgv; q.supervisor = String(val(l,"supervisor") ?? "").trim(); q.item = String(val(l,"item") ?? "").trim(); }
    });
    const ts = ordem.map(v => T[v]).map(t => { if (!t.placa) semPlaca++; return t; }).map(t => ({viagem:t.viagem, placa:t.placa, transp:t.transp, operador:t.operador, inicio:t.inicio,
      nf1: t.nfMin ? t.nfMin.s : "", nf2: t.nfMax ? t.nfMax.s : "", nfs:t.nfs.size, peso:Math.round(t.peso*100)/100,
      clientes: t.ord.map(k => { const q = t.cls[k], dois = t.ord.some(o => o !== k && chaveCli(t.cls[o].cliente) === chaveCli(q.cliente));
        return {cliente: dois && q.bairro ? q.cliente + " (" + q.bairro + ")" : q.cliente, bairro:q.bairro, chave:q.chave, seq:q.seq, nfs:q.nfs.size, peso:Math.round(q.peso*100)/100, supervisor:q.supervisor, item:q.item, pItens:Object.entries(q.pIt), pSups:Object.entries(q.pSup)}; })}));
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
  /** lê .xlsx, .xls (o "xls" da base Ravex é uma tabela HTML em Windows-1252) e .csv (";" ou ",", UTF-8 ou Windows-1252) */
  function abrirPlanilha(XLSX, buf){
    const u = new Uint8Array(buf), bin = (u[0] === 0x50 && u[1] === 0x4B) || (u[0] === 0xD0 && u[1] === 0xCF);
    if (bin) return XLSX.read(buf, {cellDates:true});
    let txt; try { txt = new TextDecoder("utf-8", {fatal:true}).decode(u); } catch(e) { txt = new TextDecoder("windows-1252").decode(u); }
    txt = txt.replace(/^\uFEFF/, "");
    if (/^\s*</.test(txt)) return XLSX.read(txt, {type:"string", raw:true});
    const fim = txt.search(/\r?\n/), l1 = fim > 0 ? txt.slice(0, fim) : txt.slice(0, 2000), conta = c => l1.split(c).length;
    const FS = [";", "\t", ","].sort((a, b) => conta(b) - conta(a))[0];
    return XLSX.read(txt, {type:"string", raw:true, FS});
  }
  return {MAPA, achaCol, agruparBase, abrirPlanilha, norm, num, dataMs, chaveCli, linhasCadastro, abaBase};
})();
if (typeof module !== "undefined") module.exports = {Logica};
