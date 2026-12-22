/* =====================================================================
   ExcelBackend — grava e lê os dados em TABELAS desta pasta de trabalho
   (Office.js). Mesmas funções e mesmos formatos de retorno do back-end
   "Local" da versão anterior.
   Regras de gravação:
   - cada operação relê as tabelas antes de gravar (dados de outros usuários);
   - grava só as células/linhas que mudaram (não reescreve a tabela inteira);
   - datas ficam como data/hora do Excel; no JavaScript, milissegundos.
   ===================================================================== */
const ExcelBackend = (() => {
  const FMT = "dd/mm/yyyy hh:mm", MOE = "#,##0.00";
  const VC = ["Viagem","Placa","Tipo veículo","Transportadora","Operador","Negócios","Gerentes","Status","Status manual",
    "NF primeira","NF última","Qtd NFs","Peso líquido","Início real","Atualizado em","Finalizada em"];
  const CC = ["Chave","Viagem","Seq","Cliente","Negócio","Gerente","Supervisor","Item principal","Qtd NFs","Peso líquido",
    "Chegada","Saída","Chegada por","Saída por","Obs"];
  /* o histórico tem 3 colunas a mais no fim (calculadas ao finalizar a viagem) */
  const HVX = ["Chegada no cliente","Valor diária","Custo total"], HVC = VC.concat(HVX);
  const SCH = {
    tViagens:          {aba:"Viagens",             cols:VC, dt:[13,14,15]},
    tClientes:         {aba:"Clientes",            cols:CC, dt:[10,11]},
    tHistViagens:      {aba:"Hist_Viagens",        cols:HVC, dt:[13,14,15,16], num:[17,18]},
    tHistClientes:     {aba:"Hist_Clientes",       cols:CC, dt:[10,11]},
    tVeiculos:         {aba:"Cad_Veiculos",        cols:["Placa","Tipo","Transportadora"]},
    tTransportadoras:  {aba:"Cad_Transportadoras", cols:["Transportadora"]},
    tGerentes:         {aba:"Cad_Gerentes",        cols:["Gerente","Diretor"]},
    tNegocios:         {aba:"Cad_Negocios",        cols:["Negócio","Diretor fixo"]},
    tStatus:           {aba:"Cad_Status",          cols:["Status"]},
    tSupervisorGerente:{aba:"Cad_Supervisores",    cols:["Supervisor","Gerente"]},
    tItens:            {aba:"Cad_Itens",           cols:["Cd Item","Descrição","Negócio"]},
    tEquipe:           {aba:"Equipe",              cols:["Nome","PIN","Perfil"]},
    tConfig:           {aba:"Config",              cols:["Parâmetro","Valor"]},
    tDiarias:          {aba:"Diarias",             cols:["Viagem","Valor diária","Atualizado por","Atualizado em"], dt:[3], num:[1]},
    tValorPlaca:       {aba:"Valor_Placa",         cols:["Placa","Valor diária","Atualizado por","Atualizado em"], dt:[3], num:[1]}
  };
  const CAD = {veic:"tVeiculos", transp:"tTransportadoras", ger:"tGerentes", neg:"tNegocios", status:"tStatus", sup:"tSupervisorGerente", item:"tItens", eq:"tEquipe"};
  const ADM = new Set(["eq"]);   // só a Equipe é exclusiva do administrador
  const STATUS_PADRAO = ["Em rota","Aguardando descarga","Descarregando","Retido","Devolução","Finalizada"];
  const NEG_PADRAO = [["ALIM. PREP.","Nelson Gabriel Fecher Junior"],["IN NATURA","Luiz Claudio Dias De Oliveira"]];

  /* ---------- utilidades ---------- */
  const N = s => String(s ?? "").replace(/ /g," ").trim().toUpperCase();
  const NA = s => N(s).normalize("NFD").replace(/[̀-ͯ]/g,"");
  const T = (v, max) => String(v ?? "").replace(/ /g," ").trim().slice(0, max || 150);
  const S = x => x == null ? "" : String(x).replace(/ /g," ").trim();
  const Nu = x => Number(x) || 0;
  const uniq = a => { const seen = {}, out = []; a.forEach(x => { const k = N(x); if (x && !seen[k]) { seen[k] = 1; out.push(x); } }); return out; };
  const lista = x => S(x) ? S(x).split(" / ").map(y => y.trim()).filter(Boolean) : [];
  const cheio = x => x !== "" && x != null;
  const simN = x => x === true || /^(SIM|TRUE|VERDADEIRO|1)$/.test(NA(x));
  const f2 = t => t ? new Date(t).toLocaleString("pt-BR",{day:"2-digit",month:"2-digit",hour:"2-digit",minute:"2-digit"}) : "";
  /** ms → número de data do Excel (hora local) */
  const ser = ms => { if (!ms) return ""; const d = new Date(Number(ms)); return (d.getTime() - d.getTimezoneOffset()*6e4)/864e5 + 25569; };
  /** número de data do Excel → ms */
  const dms = x => { if (x === "" || x == null) return null;
    if (typeof x === "number") { if (!(x > 0)) return null; const u = Math.round((x - 25569)*864e5); return u + new Date(u).getTimezoneOffset()*6e4; }
    const t = Date.parse(x); return isNaN(t) ? null : t; };
  const cel = v => v == null ? "" : (typeof v === "string" && /^=/.test(v) ? "'" + v : v);
  const colL = n => { let s = ""; while (n > 0) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1)/26); } return s; };

  /* ---------- linha da tabela ↔ objeto ---------- */
  const vDe = r => ({v:S(r[0]), pl:S(r[1]), tp:S(r[2]), tr:S(r[3]), op:S(r[4]), negs:lista(r[5]), gers:lista(r[6]), st:S(r[7]), stManual:simN(r[8]),
    nf1:S(r[9]), nf2:S(r[10]), nfs:Nu(r[11]), kg:Nu(r[12]), ini:dms(r[13]), atu:dms(r[14]), fim:dms(r[15])});
  const vLinha = v => [v.v, v.pl || "", v.tp || "", v.tr || "", v.op || "", (v.negs || []).join(" / "), (v.gers || []).join(" / "), v.st || "", v.stManual ? "Sim" : "",
    v.nf1 || "", v.nf2 || "", v.nfs || 0, v.kg || 0, ser(v.ini), ser(v.atu), ser(v.fim)];
  /** colunas extras do histórico: 1ª chegada, valor da diária e custo total (diárias de cada cliente × valor) */
  const extraH = (v, vd) => { const chs = v.cls.filter(c => c.chg).map(c => c.chg).sort((a, b) => a - b);
    const dias = v.cls.reduce((a, c) => a + (c.chg && c.sai ? Math.floor((c.sai - c.chg)/864e5) : 0), 0);
    return [ser(chs[0]), vd || "", vd && dias ? Math.round(dias*vd*100)/100 : ""]; };
  const mapaVd = rows => { const m = {}; rows.forEach(x => { m[S(x.r[0])] = Nu(x.r[1]); }); return m; };
  const mapaVp = rows => { const m = {}; rows.forEach(x => { const k = N(x.r[0]); if (k) m[k] = Nu(x.r[1]); }); return m; };
  /** valor da diária da viagem: o informado nela; se não tiver, o último valor salvo para a placa */
  const vdViagem = (v, vd, vp) => vd[v.v] || (v.pl && vp[N(v.pl)]) || 0;
  const cDe = r => ({k:S(r[0]), vg:S(r[1]), sq:Nu(r[2]), cli:S(r[3]), neg:S(r[4]), ger:S(r[5]), sup:S(r[6]), item:S(r[7]), nfs:Nu(r[8]), kg:Nu(r[9]),
    chg:dms(r[10]), sai:dms(r[11]), chgPor:S(r[12]), saiPor:S(r[13]), obs:S(r[14])});
  const cLinha = c => [c.k, c.vg, c.sq || 0, c.cli || "", c.neg || "", c.ger || "", c.sup || "", c.item || "", c.nfs || 0, c.kg || 0,
    ser(c.chg), ser(c.sai), c.chgPor || "", c.saiPor || "", c.obs || ""];
  /** objeto "limpo" para a tela (sem índices internos) */
  const limpaV = v => { const {_i, ...x} = v; x.cls = v.cls.map(c => { const {_i, vg, ...y} = c; return y; }); return x; };

  /* ---------- leitura ---------- */
  const tab = (ctx, n) => ctx.workbook.tables.getItem(n);
  /** lê tabelas pequenas numa única ida ao Excel. Devolve {nome: [{i, r}]} + _inf {nome:{cnt, vazio}} */
  async function ler(ctx, nomes, soInfo){
    const rs = nomes.map(n => { const b = tab(ctx, n).getDataBodyRange(); b.load("values"); return b; });
    const is = (soInfo || []).map(n => { const b = tab(ctx, n).getDataBodyRange(), r0 = b.getRow(0); b.load("rowCount"); r0.load("values"); return [b, r0]; });
    await ctx.sync();
    const o = {_inf:{}};
    nomes.forEach((n, k) => { const vs = rs[k].values; o[n] = vs.map((r, i) => ({i, r})).filter(x => x.r.some(cheio));
      o._inf[n] = {cnt:vs.length, vazio: vs.length === 1 && !vs[0].some(cheio)}; });
    (soInfo || []).forEach((n, k) => { const [b, r0] = is[k]; o._inf[n] = {cnt:b.rowCount, vazio: b.rowCount === 1 && !r0.values[0].some(cheio)}; });
    return o;
  }
  /** lê tabelas grandes (ou uma coluna) em partes, para não estourar o limite do Excel Online */
  async function lerGrande(ctx, n, coluna){
    const t = tab(ctx, n), b = coluna ? t.columns.getItem(coluna).getDataBodyRange() : t.getDataBodyRange();
    b.load("rowCount,columnCount"); await ctx.sync();
    const out = []; out.cnt = b.rowCount;
    for (let s = 0; s < b.rowCount; s += 4000) {
      const q = Math.min(4000, b.rowCount - s), rg = b.getCell(s, 0).getResizedRange(q - 1, b.columnCount - 1);
      rg.load("values"); await ctx.sync();
      rg.values.forEach((r, j) => { if (r.some(cheio)) out.push({i:s + j, r}); });
    }
    out.vazio = out.cnt === 1 && !out.length;
    return out;
  }
  const mapa = (rows, iK, iV) => { const m = {}; rows.forEach(x => { const k = N(x.r[iK]); if (k && !(k in m)) m[k] = S(x.r[iV]); }); return m; };
  /** chave comparável: sem acento, pontuação ou espaço duplo */
  const NK = s => NA(s).replace(/[^A-Z0-9| ]/g, " ").replace(/\s+/g, " ").replace(/ ?\| ?/g, "|").trim();
  /** junta viagens e clientes. Cliente repetido na mesma viagem (mesma chave) aparece 1 vez só: fica o que já tem chegada/saída.
      Clientes cuja viagem não está em tViagens (linha apagada à mão) ficam em orf, para a importação reaproveitar. */
  function montar(vRows, cRows){
    const m = {}, out = [], orf = {}, dup = [];
    vRows.forEach(x => { const v = vDe(x.r); if (!v.v || m[v.v]) return; v._i = x.i; v.cls = []; m[v.v] = v; out.push(v); });
    const peso = c => (c.sai ? 2 : 0) + (c.chg ? 1 : 0);
    cRows.forEach(x => { const c = cDe(x.r); c._i = x.i; if (!c.vg) return; const l = m[c.vg] ? m[c.vg].cls : (orf[c.vg] = orf[c.vg] || []);
      const j = l.findIndex(y => NK(y.k) === NK(c.k));
      if (j < 0) l.push(c); else if (peso(c) > peso(l[j])) { dup.push(l[j]._i); l[j] = c; } else dup.push(c._i); });
    out.forEach(v => v.cls.sort((a, b) => a.sq - b.sq));
    return {lista:out, m, orf, dup};
  }
  function cfgDe(rows){
    const o = {alertaH:4, ultImp:null, iAl:null, iImp:null};
    rows.forEach(x => { const k = NA(x.r[0]); if (k.startsWith("ALERTA")) { o.alertaH = Number(x.r[1]) || 4; o.iAl = x.i; } else if (k.includes("IMPORTA")) { o.ultImp = dms(x.r[1]); o.iImp = x.i; } });
    return o;
  }

  /* ---------- gravação (enfileira; o ctx.sync() grava) ---------- */
  function fmtDatas(ctx, n, ini, qtd, c0, larg){
    if (!qtd) return; const b = tab(ctx, n).getDataBodyRange();
    const aplica = (cs, f) => (cs || []).forEach(c => { if (c0 != null && (c < c0 || c >= c0 + larg)) return;
      b.getCell(ini, c).getResizedRange(qtd - 1, 0).numberFormat = Array.from({length:qtd}, () => [f]); });
    aplica(SCH[n].dt, FMT); aplica(SCH[n].num, MOE);   // colunas de valor em reais (não herdam o formato de data da vizinha)
  }
  /** grava valores numa linha existente a partir da coluna c0 */
  function por(ctx, n, i, c0, vals){
    tab(ctx, n).getDataBodyRange().getCell(i, c0).getResizedRange(0, vals.length - 1).values = [vals.map(cel)];
    fmtDatas(ctx, n, i, 1, c0, vals.length);
  }
  /** acrescenta linhas no fim da tabela (usa a linha vazia inicial, se houver). inf = {cnt, vazio} */
  function anexarQ(ctx, n, linhas, inf){
    if (!linhas.length) return inf; let ls = linhas.map(r => r.map(cel)), ini = inf.cnt;
    if (inf.vazio) { por(ctx, n, 0, 0, linhas[0]); ls = ls.slice(1); ini = 1; }
    if (ls.length) { tab(ctx, n).rows.add(null, ls); fmtDatas(ctx, n, ini, ls.length); }
    return {cnt: inf.vazio ? 1 + ls.length : inf.cnt + ls.length, vazio:false};
  }
  async function anexar(ctx, n, linhas, inf){
    for (let s = 0; s < linhas.length; s += 1000) { inf = anexarQ(ctx, n, linhas.slice(s, s + 1000), inf); await ctx.sync(); }
    return inf;
  }
  /** apaga linhas (de baixo para cima). Se for apagar todas, limpa a primeira em vez de apagar. */
  function apagar(ctx, n, idxs, cnt){
    const u = [...new Set(idxs)].sort((a, b) => b - a), t = tab(ctx, n); if (!u.length) return;
    const todas = u.length >= cnt, menor = u[u.length - 1];
    u.forEach(i => { if (todas && i === menor) t.getDataBodyRange().getRow(i).clear("Contents"); else t.rows.getItemAt(i).delete(); });
  }
  /** grava em lotes (sincroniza a cada 250 operações) */
  function lote(ctx){ let k = 0; return {
    async por(n, i, c0, vals){ por(ctx, n, i, c0, vals); if (++k % 250 === 0) await ctx.sync(); },
    async fim(){ await ctx.sync(); } }; }
  async function substituir(ctx, n, linhas){
    const t = tab(ctx, n), b = t.getDataBodyRange(); b.load("rowCount,columnCount"); await ctx.sync();
    if (b.rowCount > 1) b.getCell(1, 0).getResizedRange(b.rowCount - 2, b.columnCount - 1).delete("Up");
    t.getDataBodyRange().getRow(0).clear("Contents"); await ctx.sync();
    await anexar(ctx, n, linhas, {cnt:1, vazio:true});
  }

  /* ---------- abas-base pré-carregadas (ESTRUTURA COMERCIAL, BASE ITENS, BASE VEÍCULOS) ----------
     O app lê estas abas direto pelos nomes das colunas. Os cadastros do painel (tabelas t...)
     só complementam: o que estiver no cadastro tem prioridade sobre a aba-base. */
  const BASES = {
    veic: {aba:"BASE VEÍCULOS",       cols:[["PLACA","Placa"],["TIPOVEÍCULO","TIPO VEÍCULO","Tipo veículo","Tipo"],["TRANSPORTADOR","Transportadora"]]},
    sup:  {aba:"ESTRUTURA COMERCIAL", cols:[["NM_SUPERVISOR","Supervisor"],["NM_TATICO","Gerente"]]},
    ger:  {aba:"ESTRUTURA COMERCIAL", cols:[["GERENTE"],["DIRETOR"],["NEGOCIO"]]},
    item: {aba:"BASE ITENS",          cols:[["Cd Item","Código item"],["Nm Item","Descrição"],["NEGOCIO AGRUP","Negócio"]]}
  };
  const cacheB = {};
  async function lerBase(ctx, tipo, fresco){
    const b = BASES[tipo], c = cacheB[tipo]; if (!fresco && c && Date.now() - c.t < 6e5) return c.rows;
    const ws = ctx.workbook.worksheets.getItemOrNullObject(b.aba); await ctx.sync();
    let out = [];
    if (!ws.isNullObject) {
      const u = ws.getUsedRange(true); u.load("rowCount,columnCount"); const h = u.getRow(0); h.load("values"); await ctx.sync();
      const heads = h.values[0].map(x => NA(x)), js = b.cols.map(alts => { for (const a of alts) { const j = heads.indexOf(NA(a)); if (j >= 0) return j; } return -1; });
      if (js[0] >= 0) for (let s = 1; s < u.rowCount; s += 5000) {
        const q = Math.min(5000, u.rowCount - s), rgs = js.map(j => j < 0 ? null : u.getCell(s, j).getResizedRange(q - 1, 0));
        rgs.forEach(r => r && r.load("values")); await ctx.sync();
        for (let i = 0; i < q; i++) { const row = rgs.map(r => r ? S(r.values[i][0]) : ""); if (row[0]) out.push(row); }
      }
    }
    cacheB[tipo] = {t:Date.now(), rows:out}; return out;
  }
  /** linhas-base de um tipo de cadastro (transportadoras vêm da BASE VEÍCULOS) */
  async function baseDe(ctx, t, fresco){
    if (t === "transp") return uniq((await lerBase(ctx, "veic", fresco)).map(r => r[2])).map(x => [x]);
    return BASES[t] ? lerBase(ctx, t, fresco) : [];
  }
  /** cadastro (prioridade) + aba-base, sem repetir a chave. Campo vazio no cadastro usa o da base. */
  function juntar(cadRows, baseRows, nc){
    const bm = {}; baseRows.forEach(r => { const k = N(r[0]); if (k && !(k in bm)) bm[k] = r; });
    const vis = new Set(), out = [];
    cadRows.forEach(x => { const k = N(x.r[0]); if (!k || vis.has(k)) return; vis.add(k); const b = bm[k] || [];
      out.push({r:Array.from({length:nc}, (_, j) => S(x.r[j]) || S(b[j])), origem:"cad", i:x.i}); });
    baseRows.forEach(r => { const k = N(r[0]); if (!k || vis.has(k)) return; vis.add(k); out.push({r:Array.from({length:nc}, (_, j) => S(r[j])), origem:"base"}); });
    return out;
  }
  const mapaJ = (js, iV) => { const m = {}; js.forEach(x => { m[N(x.r[0])] = x.r[iV]; }); return m; };

  /* ---------- tabelas: cria as que faltarem ---------- */
  let pronto = false;
  async function garantir(ctx){
    if (pronto) return;
    const ts = ctx.workbook.tables, ws = ctx.workbook.worksheets; ts.load("items/name"); ws.load("items/name"); await ctx.sync();
    const tem = new Set(ts.items.map(t => t.name)), abas = new Set(ws.items.map(w => w.name.toUpperCase()));
    const faltam = Object.keys(SCH).filter(n => !tem.has(n));
    for (const n of faltam) {
      const sc = SCH[n]; let nome = sc.aba, k = 2; while (abas.has(nome.toUpperCase())) nome = sc.aba + " " + k++; abas.add(nome.toUpperCase());
      const w = ctx.workbook.worksheets.add(nome), end = colL(sc.cols.length), end2 = end + "2";
      w.getRange("A1:" + end + "1").values = [sc.cols];
      const t = w.tables.add("A1:" + end + "1", true); t.name = n; t.style = "TableStyleMedium2";
      w.getRange("A1:" + end2).format.columnWidth = 105;
      if (n === "tDiarias" || n === "tValorPlaca") w.visibility = "Hidden";   // aba de apoio: fica oculta, só a aba Painel fica à vista
      await ctx.sync();
    }
    await migrarHist(ctx);
    await formatarValores(ctx);
    pronto = true;
  }
  /** planilhas antigas: acrescenta as colunas novas no fim de tHistViagens e preenche as viagens que já estão lá */
  async function migrarHist(ctx){
    const t = tab(ctx, "tHistViagens"), h = t.getHeaderRowRange(); h.load("values"); await ctx.sync();
    const tem = h.values[0].map(x => S(x)), falta = HVX.filter(c => !tem.includes(c));
    if (!falta.length) return;
    if (tem.length + falta.length !== HVC.length) throw new Error("A tabela do histórico (aba Hist_Viagens) está com colunas diferentes do esperado. Não mexa nas colunas dela.");
    falta.forEach(c => t.columns.add(null, null, c)); await ctx.sync();
    const hv = await lerGrande(ctx, "tHistViagens"), hc = await lerGrande(ctx, "tHistClientes"), L = await ler(ctx, ["tDiarias"]), vd = mapaVd(L.tDiarias);
    const {lista} = montar(hv, hc);
    for (let s = 0; s < lista.length; s += 500) { lista.slice(s, s + 500).forEach(v => por(ctx, "tHistViagens", v._i, 16, extraH(v, vd[v.v]))); await ctx.sync(); }
  }
  /** corrige o formato das colunas em reais das linhas que já existem (1x por abertura do painel) */
  async function formatarValores(ctx){
    const ns = ["tHistViagens","tDiarias","tValorPlaca"], bs = ns.map(n => { const b = tab(ctx, n).getDataBodyRange(); b.load("rowCount"); return b; });
    await ctx.sync();
    ns.forEach((n, k) => fmtDatas(ctx, n, 0, bs[k].rowCount, null, 0));
    tab(ctx, "tHistViagens").getDataBodyRange().getCell(0, 16).format.columnWidth = 125;   // "Chegada no cliente" sem cortar
    await ctx.sync();
  }
  async function tabelasExistem(ctx){ const ts = ctx.workbook.tables; ts.load("items/name"); await ctx.sync(); return new Set(ts.items.map(t => t.name)); }
  const run = fn => Excel.run(async ctx => { try { return await fn(ctx); } catch(e) {
    if (e && /ItemNotFound/i.test(e.code || "")) { pronto = false; throw new Error("Não encontrei as tabelas do app nesta planilha. Feche e abra o painel de novo (o app recria as que faltarem)."); }
    throw e; } });

  /* ---------- usuários ---------- */
  async function hash(nome, pin){ const b = await crypto.subtle.digest("SHA-256", new TextEncoder().encode(N(nome) + "|" + String(pin).trim()));
    return [...new Uint8Array(b)].map(x => x.toString(16).padStart(2,"0")).join(""); }
  function usuario(eq, cred){ const u = eq.find(x => N(x.r[0]) === N(cred && cred.nome) && S(x.r[1]) && S(x.r[1]) === (cred && cred.h));
    if (!u) throw new Error("PIN inválido"); return {nome:S(u.r[0]), admin:NA(u.r[2]) === "ADMINISTRADOR", visitante:NA(u.r[2]) === "VISITANTE"}; }
  /** quem pode mexer nos dados (todos menos o visitante, que só consulta o painel) */
  function operador(eq, cred){ const u = usuario(eq, cred); if (u.visitante) throw new Error("Visitante só pode consultar o painel"); return u; }
  function admin(eq, cred){ const u = usuario(eq, cred); if (!u.admin) throw new Error("Somente administradores podem fazer isso"); return u; }
  function statusAuto(v){ if (v.stManual) return; v.st = v.cls.some(c => c.chg && !c.sai) ? "Aguardando descarga" : "Em rota"; }
  /** acrescenta nomes que ainda não existem na 1ª coluna de um cadastro */
  function garanteQ(ctx, n, rows, inf, nomes, ja){
    const tem = new Set(rows.map(x => N(x.r[0])).concat((ja || []).map(N))), add = uniq(nomes).filter(x => x && !/^SEM /i.test(x) && !tem.has(N(x)));
    return anexarQ(ctx, n, add.map(x => [T(x, 100)].concat(Array(SCH[n].cols.length - 1).fill(""))), inf);
  }

  async function reaplicar(){
    return run(async ctx => {
      const sup = juntar(await lerGrande(ctx, "tSupervisorGerente"), await baseDe(ctx, "sup", true), 2), it = juntar(await lerGrande(ctx, "tItens"), await baseDe(ctx, "item", true), 3);
      const mSup = mapaJ(sup, 1), mIt = mapaJ(it, 2), L = await ler(ctx, ["tViagens","tClientes"]), {lista:vs} = montar(L.tViagens, L.tClientes), W = lote(ctx);
      for (const v of vs) {
        for (const c of v.cls) { const neg = mIt[N(c.item)] || "SEM NEGÓCIO", ger = mSup[N(c.sup)] || "SEM GERENTE";
          if (neg !== c.neg || ger !== c.ger) { c.neg = neg; c.ger = ger; await W.por("tClientes", c._i, 4, [neg, ger]); } }
        if (!v.negs.length) { const x = uniq(v.cls.map(c => c.neg).filter(y => !/^SEM /.test(y))); if (x.length) await W.por("tViagens", v._i, 5, [x.join(" / ")]); }
        if (!v.gers.length) { const x = uniq(v.cls.map(c => c.ger).filter(y => !/^SEM /.test(y))); if (x.length) await W.por("tViagens", v._i, 6, [x.join(" / ")]); }
      }
      await W.fim(); return true;
    });
  }

  return {
    SCH, BASES,
    async getEquipe(){
      return run(async ctx => { const tem = await tabelasExistem(ctx); if (!tem.has("tEquipe")) return [];
        const L = await ler(ctx, ["tEquipe"]); return L.tEquipe.map(x => S(x.r[0])).filter(Boolean); });
    },
    async setup(nome, pin){
      nome = T(nome, 60); pin = String(pin || "").trim(); if (!nome || pin.length < 4) throw new Error("Informe o nome e um PIN de pelo menos 4 dígitos");
      const h = await hash(nome, pin);
      return run(async ctx => {
        await garantir(ctx);
        const L = await ler(ctx, ["tEquipe","tStatus","tNegocios","tConfig"]);
        if (L.tEquipe.length) throw new Error("O administrador já foi criado. Atualize a página.");
        anexarQ(ctx, "tEquipe", [[nome, h, "Administrador"]], L._inf.tEquipe);
        if (!L.tStatus.length) anexarQ(ctx, "tStatus", STATUS_PADRAO.map(s => [s]), L._inf.tStatus);
        if (!L.tNegocios.length) anexarQ(ctx, "tNegocios", NEG_PADRAO.map(r => r.slice()), L._inf.tNegocios);
        if (!L.tConfig.length) anexarQ(ctx, "tConfig", [["Alerta (horas no cliente)", 4], ["Última importação", ""]], L._inf.tConfig);
        await ctx.sync();
        return {nome, h};
      });
    },
    hash,
    async getData(cred){
      return run(async ctx => {
        await garantir(ctx);
        const L = await ler(ctx, ["tEquipe","tViagens","tClientes","tConfig","tStatus","tTransportadoras","tNegocios","tGerentes","tVeiculos","tDiarias","tValorPlaca"]);
        const u = usuario(L.tEquipe, cred), cfg = cfgDe(L.tConfig), {lista:vs} = montar(L.tViagens, L.tClientes);
        const vd = mapaVd(L.tDiarias), vp = mapaVp(L.tValorPlaca); vs.forEach(v => { v.vd = vdViagem(v, vd, vp); v.vdPl = !vd[v.v] && !!v.vd; });
        const c0 = x => S(x.r[0]);
        const veic = juntar(L.tVeiculos, await baseDe(ctx, "veic"), 3), transp = juntar(L.tTransportadoras, await baseDe(ctx, "transp"), 1), ger = juntar(L.tGerentes, await baseDe(ctx, "ger"), 3);
        return {vpl:vp, eu:u.nome, admin:u.admin, visitante:u.visitante, agora:Date.now(), alertaH:cfg.alertaH, ultImp:cfg.ultImp,
          viagens: vs.filter(v => !v.fim).map(limpaV),
          listas:{status:L.tStatus.map(c0).filter(Boolean), transp:transp.map(x => x.r[0]),
            neg:L.tNegocios.map(x => [S(x.r[0]), S(x.r[1])]).filter(x => x[0]),
            ger:ger.map(x => x.r), veic:veic.map(x => x.r)}};
      });
    },
    async importarBase(cred, ts, info){
      if (!ts || !ts.length) throw new Error("Nenhuma viagem no arquivo");
      return run(async ctx => {
        await garantir(ctx);
        const L = await ler(ctx, ["tEquipe","tViagens","tClientes","tVeiculos","tTransportadoras","tGerentes","tNegocios","tConfig"]);
        operador(L.tEquipe, cred);   // operador também importa a base
        const sup = juntar(await lerGrande(ctx, "tSupervisorGerente"), await baseDe(ctx, "sup", true), 2), it = juntar(await lerGrande(ctx, "tItens"), await baseDe(ctx, "item", true), 3);
        const hv = await lerGrande(ctx, "tHistViagens", "Viagem"), bTr = await baseDe(ctx, "transp", true), bGer = await baseDe(ctx, "ger", true);
        const mSup = mapaJ(sup, 1), mIt = mapaJ(it, 2), fin = new Set(hv.map(x => S(x.r[0])));
        const mT = new Set(juntar(L.tTransportadoras, bTr, 1).map(x => N(x.r[0])));
        const mV = {}; juntar(L.tVeiculos, await baseDe(ctx, "veic"), 3).forEach(x => { mV[N(x.r[0])] = [x.r[1], x.r[2]]; });
        const {m:iv, orf, dup} = montar(L.tViagens, L.tClientes), agora = Date.now(), W = lote(ctx);
        const o = {novas:0, atualizadas:0, jaFinalizadas:0, clientesNovos:0, pend:{ger:0, neg:0, placa:0, semPlaca:0, transp:0}, info:info || {}};
        const nomesG = [], nomesN = [], novasV = [], novosC = [];
        for (const t of ts) {
          const vg = T(t.viagem, 30); if (!vg) continue;
          if (fin.has(vg) && !iv[vg]) { o.jaFinalizadas++; continue; }
          const cls = (t.clientes || []).map(c => { const ger = mSup[N(c.supervisor)] || "", neg = mIt[N(c.item)] || "";
            if (!ger) o.pend.ger++; if (!neg) o.pend.neg++; return {...c, ger, neg}; });
          /* principal = negócio e gerente de MAIOR PESO da carga inteira (somando os itens); vem em 1º na lista */
          const pN = {}, pG = {}, soma = (m, k, kg) => { if (k) m[k] = (m[k] || 0) + (Number(kg) || 0); };
          cls.forEach(c => { if (c.pItens) c.pItens.forEach(([it, kg]) => soma(pN, mIt[N(it)], kg)); else soma(pN, c.neg, c.peso);
            if (c.pSups) c.pSups.forEach(([sp, kg]) => soma(pG, mSup[N(sp)], kg)); else soma(pG, c.ger, c.peso); });
          const prin = (m, l) => { const k = Object.keys(m).sort((a, b) => m[b] - m[a])[0]; return k ? uniq([k].concat(l)) : l; };
          const negs = prin(pN, uniq(cls.map(c => c.neg).filter(Boolean))), gers = prin(pG, uniq(cls.map(c => c.ger).filter(Boolean)));
          const mesmo = (a, b) => a.length === b.length && a.every(x => b.some(y => N(y) === N(x)));
          const placa = T(String(t.placa || "").toUpperCase(), 12), vi = placa ? mV[N(placa)] : null;
          if (!placa) o.pend.semPlaca++; else if (!vi) o.pend.placa++;
          const transp = T((vi && vi[1]) || t.transp, 80); if (!transp || !mT.has(N(transp))) o.pend.transp++;
          nomesG.push(...gers); nomesN.push(...negs);
          let v = iv[vg];
          if (v && v._i != null) {
            Object.assign(v, {op:T(t.operador,60), nf1:T(t.nf1,20), nf2:T(t.nf2,20), nfs:Number(t.nfs)||0, kg:Math.round((Number(t.peso)||0)*100)/100, atu:agora});
            if (t.inicio) v.ini = Number(t.inicio);
            await W.por("tViagens", v._i, 4, [v.op]);
            await W.por("tViagens", v._i, 9, [v.nf1, v.nf2, v.nfs, v.kg, ser(v.ini), ser(v.atu)]);
            if (!v.pl && placa) { v.pl = placa; v.tp = (vi && vi[0]) || ""; await W.por("tViagens", v._i, 1, [v.pl, v.tp]); }
            if (!v.tr && transp) { v.tr = transp; await W.por("tViagens", v._i, 3, [v.tr]); }
            if ((!v.negs.length || (mesmo(v.negs, negs) && N(v.negs[0]) !== N(negs[0]))) && negs.length) { v.negs = negs; await W.por("tViagens", v._i, 5, [negs.join(" / ")]); }
            if ((!v.gers.length || (mesmo(v.gers, gers) && N(v.gers[0]) !== N(gers[0]))) && gers.length) { v.gers = gers; await W.por("tViagens", v._i, 6, [gers.join(" / ")]); }
            o.atualizadas++;
          } else if (!v) {
            v = iv[vg] = {v:vg, pl:placa, tp:(vi && vi[0]) || "", tr:transp, op:T(t.operador,60), negs, gers, st:"Em rota", stManual:false,
              nf1:T(t.nf1,20), nf2:T(t.nf2,20), nfs:Number(t.nfs)||0, kg:Math.round((Number(t.peso)||0)*100)/100, ini:t.inicio ? Number(t.inicio) : null, atu:agora, fim:null, cls:orf[vg] || []};
            delete orf[vg];   // clientes que ficaram sem a viagem (linha apagada à mão) são reaproveitados, não duplicados
            novasV.push(v); o.novas++;
          }
          for (const c of cls) {
            /* mesma viagem + mesmo cliente + mesmo bairro = 1 entrega; aceita a chave antiga (sem bairro) das linhas já gravadas */
            const k = T(vg + "|" + (c.chave || N(c.cliente)), 200), kVelha = NK(vg + "|" + N(c.cliente));
            let q = v.cls.find(x => NK(x.k) === NK(k)) || v.cls.find(x => NK(x.k) === kVelha && !v.cls.some(y => y !== x && NK(y.k) === NK(k)));
            if (q && q.k !== k) { q.k = k; if (q._i != null) await W.por("tClientes", q._i, 0, [k]); }
            const d = {sq:Number(c.seq)||0, cli:T(c.cliente), neg:c.neg || "SEM NEGÓCIO", ger:c.ger || "SEM GERENTE", sup:T(c.supervisor,80), item:T(c.item,20),
              nfs:Number(c.nfs)||0, kg:Math.round((Number(c.peso)||0)*100)/100};
            if (q) { Object.assign(q, d); if (q._i != null) await W.por("tClientes", q._i, 1, [vg, q.sq, q.cli, q.neg, q.ger, q.sup, q.item, q.nfs, q.kg]); }
            else { q = {k, vg, chg:null, sai:null, chgPor:"", saiPor:"", obs:"", ...d}; v.cls.push(q); novosC.push(q); o.clientesNovos++; }
          }
        }
        await W.fim();
        await anexar(ctx, "tViagens", novasV.map(vLinha), L._inf.tViagens);
        await anexar(ctx, "tClientes", novosC.map(cLinha), L._inf.tClientes);
        if (dup.length) { try { apagar(ctx, "tClientes", dup, L._inf.tClientes.cnt + novosC.length); await ctx.sync(); o.duplicadosApagados = dup.length; }
          catch(e) { o.duplicadosApagados = 0; } }   // com filtro ligado na aba o Excel pode recusar; o painel já mostra 1 vez só
        garanteQ(ctx, "tGerentes", L.tGerentes, L._inf.tGerentes, nomesG, bGer.map(r => r[0]));
        garanteQ(ctx, "tNegocios", L.tNegocios, L._inf.tNegocios, nomesN);
        const cfg = cfgDe(L.tConfig);
        if (cfg.iImp != null) { por(ctx, "tConfig", cfg.iImp, 1, [ser(agora)]); tab(ctx, "tConfig").getDataBodyRange().getCell(cfg.iImp, 1).numberFormat = [[FMT]]; }
        else anexarQ(ctx, "tConfig", [["Última importação", ser(agora)]], L._inf.tConfig);
        await ctx.sync();
        return o;
      });
    },
    async editarViagem(cred, viagem, x){
      return run(async ctx => {
        const L = await ler(ctx, ["tEquipe","tViagens","tClientes","tVeiculos","tDiarias","tValorPlaca"]), u = operador(L.tEquipe, cred);
        const {m} = montar(L.tViagens, L.tClientes), v = m[String(viagem)];
        if (!v || v.fim) throw new Error("Viagem não encontrada (pode ter sido finalizada). Atualize a tela.");
        if ("placa" in x) { v.pl = T(String(x.placa || "").toUpperCase(), 12); const vi = L.tVeiculos.find(r => N(r.r[0]) === N(v.pl)); v.tp = vi ? S(vi.r[1]) : ""; }
        if ("transp" in x) v.tr = T(x.transp, 80);
        por(ctx, "tViagens", v._i, 1, [v.pl, v.tp, v.tr]);
        if ("negs" in x) v.negs = uniq((x.negs || []).map(y => T(y, 60)));
        if ("gers" in x) v.gers = uniq((x.gers || []).map(y => T(y, 80)));
        por(ctx, "tViagens", v._i, 5, [v.negs.join(" / "), v.gers.join(" / ")]);
        if ("status" in x && x.status !== v.st) por(ctx, "tViagens", v._i, 7, [T(x.status, 40), "Sim"]);
        if ("vd" in x) { const val = Math.max(0, Math.round(Nu(x.vd)*100)/100), lin = [v.v, val || "", u.nome, ser(Date.now())], ex = L.tDiarias.find(r => S(r.r[0]) === v.v);
          if (ex) por(ctx, "tDiarias", ex.i, 0, lin); else if (val) anexarQ(ctx, "tDiarias", [lin], L._inf.tDiarias);
          /* guarda o valor também para a placa: as próximas viagens dela já vêm com esse valor */
          if (val && v.pl && x.padrao !== false) { const lp = [v.pl, val, u.nome, ser(Date.now())], ep = L.tValorPlaca.find(r => N(r.r[0]) === N(v.pl));
            if (ep) por(ctx, "tValorPlaca", ep.i, 0, lp); else anexarQ(ctx, "tValorPlaca", [lp], L._inf.tValorPlaca); } }
        await ctx.sync(); return true;
      });
    },
    async registrar(cred, chave, h, obs){
      return run(async ctx => {
        const L = await ler(ctx, ["tEquipe","tViagens","tClientes","tDiarias","tValorPlaca"], ["tHistViagens","tHistClientes"]), u = operador(L.tEquipe, cred);
        const {lista:vs} = montar(L.tViagens, L.tClientes);
        const v = vs.find(y => !y.fim && y.cls.some(c => c.k === chave)); if (!v) throw new Error("Cliente não encontrado (a viagem pode ter sido finalizada). Atualize a tela.");
        const c = v.cls.find(y => y.k === chave), agora = Date.now();
        let chg = c.chg, sai = c.sai, chgPor = c.chgPor, saiPor = c.saiPor;
        if (h && "chegada" in h) { chg = h.chegada === "" || h.chegada == null ? null : Number(h.chegada); chgPor = chg ? u.nome : ""; }
        if (h && "saida" in h) { sai = h.saida === "" || h.saida == null ? null : Number(h.saida); saiPor = sai ? u.nome : ""; }
        if (sai && !chg) throw new Error("Registre a chegada antes da saída");
        if ((chg && chg > agora + 6e5) || (sai && sai > agora + 6e5)) throw new Error("Horário no futuro");
        if (chg && sai && sai < chg) throw new Error("Saída antes da chegada");
        Object.assign(c, {chg, sai, chgPor, saiPor});
        const o = T(obs, 200); if (o) c.obs = T((c.obs ? c.obs + " | " : "") + u.nome + ": " + o, 600);
        if (v.cls.every(y => y.sai)) {
          v.st = "Finalizada"; v.fim = agora;
          const vd = mapaVd(L.tDiarias), val = vdViagem(v, vd, mapaVp(L.tValorPlaca));
          if (val && !vd[v.v]) anexarQ(ctx, "tDiarias", [[v.v, val, "valor da placa", ser(agora)]], L._inf.tDiarias);   // o histórico fica com o valor usado
          anexarQ(ctx, "tHistViagens", [vLinha(v).concat(extraH(v, val))], L._inf.tHistViagens);
          anexarQ(ctx, "tHistClientes", v.cls.map(cLinha), L._inf.tHistClientes);
          apagar(ctx, "tClientes", v.cls.map(y => y._i), L._inf.tClientes.cnt);
          apagar(ctx, "tViagens", [v._i], L._inf.tViagens.cnt);
          await ctx.sync();
          return {finalizada:true};
        }
        por(ctx, "tClientes", c._i, 10, [ser(c.chg), ser(c.sai), c.chgPor, c.saiPor, c.obs]);
        const st0 = v.st; statusAuto(v); if (v.st !== st0) por(ctx, "tViagens", v._i, 7, [v.st]);
        await ctx.sync();
        return {finalizada:false, chg:c.chg, sai:c.sai, chgPor:c.chgPor, saiPor:c.saiPor, obs:c.obs};
      });
    },
    async getHistorico(cred, q){
      return run(async ctx => {
        const L = await ler(ctx, ["tEquipe","tDiarias"]); operador(L.tEquipe, cred);
        const vd = {}; L.tDiarias.forEach(x => { vd[S(x.r[0])] = Nu(x.r[1]); });
        const hv = await lerGrande(ctx, "tHistViagens"), hc = await lerGrande(ctx, "tHistClientes");
        const {lista:vs0} = montar(hv, hc), qq = N(q);
        let vs = vs0; if (qq) vs = vs.filter(v => [v.v, v.pl, v.tr, v.cls.map(c => c.cli).join(" ")].some(x => N(x).includes(qq)));
        return vs.sort((a, b) => (b.fim || 0) - (a.fim || 0)).slice(0, 80).map(v => ({v:v.v, pl:v.pl, tr:v.tr, negs:v.negs.join(" / "), gers:v.gers.join(" / "), cls:v.cls.length, ini:f2(v.ini), fim:f2(v.fim),
          chg:f2(v.cls.filter(c => c.chg).map(c => c.chg).sort((x, y) => x - y)[0]),
          dias:v.cls.reduce((a, c) => a + (c.chg && c.sai ? Math.floor((c.sai - c.chg)/864e5) : 0), 0), vd:vd[v.v] || 0}));
      });
    },
    async desarquivar(cred, viagem){
      viagem = String(viagem);
      return run(async ctx => {
        const L = await ler(ctx, ["tEquipe","tViagens"], ["tClientes"]); operador(L.tEquipe, cred);
        if (L.tViagens.some(x => S(x.r[0]) === viagem)) throw new Error("Essa viagem já está no painel");
        const hv = await lerGrande(ctx, "tHistViagens"), hc = await lerGrande(ctx, "tHistClientes");
        const {m} = montar(hv, hc), v = m[viagem]; if (!v) throw new Error("Viagem não está no histórico");
        const iv = hv.filter(x => S(x.r[0]) === viagem).map(x => x.i), ic = hc.filter(x => S(x.r[1]) === viagem).map(x => x.i);
        v.fim = null; v.stManual = false;
        if (v.cls.length) { const ult = v.cls.reduce((a, b) => (b.sai || 0) > (a.sai || 0) ? b : a); ult.sai = null; ult.saiPor = ""; }
        statusAuto(v);
        anexarQ(ctx, "tViagens", [vLinha(v)], L._inf.tViagens);
        anexarQ(ctx, "tClientes", v.cls.map(cLinha), L._inf.tClientes);
        apagar(ctx, "tHistClientes", ic, hc.cnt);
        apagar(ctx, "tHistViagens", iv, hv.cnt);
        await ctx.sync(); return true;
      });
    },
    async getExport(cred, o){
      return run(async ctx => {
        const L = await ler(ctx, ["tEquipe","tDiarias"]); admin(L.tEquipe, cred);
        const vd = {}; L.tDiarias.forEach(x => { vd[S(x.r[0])] = Nu(x.r[1]); });
        const de = Number(o.de), ate = Number(o.ate) + 864e5 - 1, out = [];
        const hv = await lerGrande(ctx, "tHistViagens"), hc = await lerGrande(ctx, "tHistClientes");
        let vs = montar(hv, hc).lista.filter(v => v.fim >= de && v.fim <= ate);
        if (o.andamento) { const A = await ler(ctx, ["tViagens","tClientes"]); vs = vs.concat(montar(A.tViagens, A.tClientes).lista.filter(v => !v.fim)); }
        vs.forEach(v => v.cls.forEach(c => out.push([v.v, v.pl, v.tp, v.tr, v.op, v.negs.join(" / "), v.gers.join(" / "), v.st, v.nf1, v.nf2, v.ini,
          c.sq, c.cli, c.neg, c.ger, c.nfs, c.kg, c.chg, c.sai, c.chg && c.sai ? (c.sai - c.chg)/36e5 : "", c.chg && c.sai ? Math.floor((c.sai - c.chg)/864e5) : "",
          c.chgPor, c.saiPor, c.obs, v.fim || "", vd[v.v] || "", vd[v.v] && c.chg && c.sai ? Math.floor((c.sai - c.chg)/864e5)*vd[v.v] : ""])));
        return out;
      });
    },
    async listCad(cred, t, q){
      if (!CAD[t]) throw new Error("Cadastro inválido");
      return run(async ctx => {
        const L = await ler(ctx, ["tEquipe"]), u = operador(L.tEquipe, cred); if (t === "eq" && !u.admin) throw new Error("Somente administradores");
        const qq = N(q), nc = SCH[CAD[t]].cols.length; let v = juntar(await lerGrande(ctx, CAD[t]), await baseDe(ctx, t), nc); const total = v.length;
        if (qq) v = v.filter(x => x.r.some(y => N(y).includes(qq)));
        const achados = v.length; v = v.slice(0, 300);
        return {total, achados, origem:v.map(x => x.origem), aba:BASES[t === "transp" ? "veic" : t] ? BASES[t === "transp" ? "veic" : t].aba : "",
          rows:v.map(x => x.r.map((y, j) => t === "eq" && j === 1 ? (y ? "••••" : "") : y))};
      });
    },
    async saveCad(cred, t, obj, chaveAnt){
      const n = CAD[t]; if (!n) throw new Error("Cadastro inválido");
      const nomes = {veic:["Placa","Tipo","Transportadora"], transp:["Transportadora"], ger:["Gerente","Diretor"], neg:["Negócio","Diretor fixo"], status:["Status"],
        sup:["Supervisor","Gerente"], item:["Cd Item","Descrição","Negócio"], eq:["Nome","PIN","Perfil"]}[t];
      const vals = nomes.map(c => T(obj[c])); if (!vals[0]) throw new Error("Preencha: " + nomes[0]);
      if (t === "veic") { vals[0] = vals[0].toUpperCase(); vals[1] = vals[1].toUpperCase(); }
      if (t === "eq") { if (vals[2] && !["ADMINISTRADOR","OPERADOR","VISITANTE"].includes(NA(vals[2]))) throw new Error("Perfil: Administrador, Operador ou Visitante"); if (vals[1]) vals[1] = await hash(vals[0], vals[1]); }
      await run(async ctx => {
        const L = await ler(ctx, ["tEquipe"]), u = operador(L.tEquipe, cred); if (ADM.has(t) && !u.admin) throw new Error("Somente administradores");
        const rs = await lerGrande(ctx, n), alvo = N(chaveAnt || vals[0]), x = rs.find(r => N(r.r[0]) === alvo);
        if (!chaveAnt && x) throw new Error(nomes[0] + " já cadastrado. Use Editar.");
        if (t === "eq") { if (!vals[1] && x) { if (N(x.r[0]) !== N(vals[0])) throw new Error("Ao trocar o nome, defina um novo PIN"); vals[1] = S(x.r[1]); }
          if (!vals[1]) throw new Error("Defina um PIN"); if (!vals[2]) vals[2] = "Operador"; }
        if (x) por(ctx, n, x.i, 0, vals); else anexarQ(ctx, n, [vals], {cnt:rs.cnt, vazio:rs.vazio});
        await ctx.sync();
        if (t === "veic") {
          if (vals[2]) { const tr = await ler(ctx, ["tTransportadoras"]); garanteQ(ctx, "tTransportadoras", tr.tTransportadoras, tr._inf.tTransportadoras, [vals[2]], (await baseDe(ctx, "transp")).map(r => r[0])); }
          const A = await ler(ctx, ["tViagens"]);
          A.tViagens.forEach(y => { if (N(y.r[1]) === N(vals[0])) { por(ctx, "tViagens", y.i, 2, [vals[1]]); if (!S(y.r[3]) && vals[2]) por(ctx, "tViagens", y.i, 3, [vals[2]]); } });
          await ctx.sync();
        }
      });
      if (t === "sup" || t === "item") await reaplicar();
      return true;
    },
    async delCad(cred, t, chave){
      const n = CAD[t]; if (!n) throw new Error("Cadastro inválido");
      return run(async ctx => {
        const L = await ler(ctx, ["tEquipe"]), u = operador(L.tEquipe, cred); if (ADM.has(t) && !u.admin) throw new Error("Somente administradores");
        if (t === "eq" && N(chave) === N(u.nome)) throw new Error("Você não pode excluir o seu próprio usuário");
        const rs = await lerGrande(ctx, n), x = rs.find(r => N(r.r[0]) === N(chave));
        if (!x) { const b = (await baseDe(ctx, t)).some(r => N(r[0]) === N(chave));
          throw new Error(b ? `Este registro vem da aba ${BASES[t === "transp" ? "veic" : t].aba}. Para excluir, apague a linha nessa aba; para corrigir, use Editar.` : "Registro não encontrado"); }
        apagar(ctx, n, [x.i], rs.cnt); await ctx.sync(); return true;
      });
    },
    async importCad(cred, t, linhas){
      const n = CAD[t]; if (!n || t === "eq") throw new Error("Cadastro inválido");
      const nomes = {veic:["Placa","Tipo","Transportadora"], transp:["Transportadora"], ger:["Gerente","Diretor"], neg:["Negócio","Diretor fixo"], status:["Status"],
        sup:["Supervisor","Gerente"], item:["Cd Item","Descrição","Negócio"]}[t];
      const vals = (linhas || []).map(r => nomes.map(c => T(r[c]))).filter(r => r[0] !== "");
      if (t === "veic") vals.forEach(r => { r[0] = r[0].toUpperCase(); r[1] = r[1].toUpperCase(); });
      if (!vals.length) throw new Error("Nenhuma linha válida");
      await run(async ctx => {
        const L = await ler(ctx, ["tEquipe"]); operador(L.tEquipe, cred);
        await substituir(ctx, n, vals);
        const extra = {veic:["tTransportadoras", 2], sup:["tGerentes", 1], item:["tNegocios", 2]}[t];
        if (extra) { const E = await ler(ctx, [extra[0]]); garanteQ(ctx, extra[0], E[extra[0]], E._inf[extra[0]], vals.map(r => r[extra[1]])); await ctx.sync(); }
      });
      if (t === "sup" || t === "item") await reaplicar();
      return {linhas:vals.length};
    },
    reaplicar,
    async saveConfig(cred, o){
      const x = Number(o && o.alertaH); if (!(x >= 1 && x <= 72)) throw new Error("Alerta entre 1 e 72 horas");
      return run(async ctx => {
        const L = await ler(ctx, ["tEquipe","tConfig"]); admin(L.tEquipe, cred); const cfg = cfgDe(L.tConfig);
        if (cfg.iAl != null) por(ctx, "tConfig", cfg.iAl, 1, [x]); else anexarQ(ctx, "tConfig", [["Alerta (horas no cliente)", x]], L._inf.tConfig);
        await ctx.sync(); return true;
      });
    },
    /** grava a exportação numa aba nova desta pasta de trabalho */
    async exportarParaAba(nomeAba, cab, linhas){
      return run(async ctx => {
        const ws = ctx.workbook.worksheets; ws.load("items/name"); await ctx.sync();
        let nome = nomeAba, k = 2; const abas = new Set(ws.items.map(w => w.name.toUpperCase())); while (abas.has(nome.toUpperCase())) nome = nomeAba + " (" + k++ + ")";
        const w = ctx.workbook.worksheets.add(nome), end = colL(cab.length);
        w.getRange("A1:" + end + "1").values = [cab];
        for (let s = 0; s < linhas.length; s += 2000) {
          const p = linhas.slice(s, s + 2000);
          w.getRange("A" + (s + 2) + ":" + end + (s + 1 + p.length)).values = p.map(r => r.map(cel));
          await ctx.sync();
        }
        const t = w.tables.add("A1:" + end + (linhas.length + 1), true); t.style = "TableStyleMedium2";
        [10, 17, 18, 24].forEach(c => { if (c < cab.length) w.getRange(colL(c + 1) + "2:" + colL(c + 1) + (linhas.length + 1)).numberFormat = linhas.map(() => [FMT]); });
        w.getRange("A1:" + end + "1").format.columnWidth = 100;
        w.activate(); await ctx.sync(); return nome;
      });
    },
    _interno: {ser, dms}
  };
})();
if (typeof module !== "undefined") module.exports = {ExcelBackend};
