/* Teste do ExcelBackend com a planilha real de referência. Uso: node testes/teste-backend.js <Controle_Descargas.xlsx> */
const path = require("path"), assert = require("assert");
const {criarExcel} = require("./mock-excel");
const XLSX0 = require("../app/lib/xlsx.full.min.js"), wb0 = XLSX0.read(require("fs").readFileSync(process.argv[2]), {cellDates:true});
const abasBase = {}; ["ESTRUTURA COMERCIAL","BASE ITENS","BASE VEÍCULOS"].forEach(n => abasBase[n] = XLSX0.utils.sheet_to_json(wb0.Sheets[n], {header:1, raw:true, defval:""}));
// MODELO=<planilha-modelo.xlsx>: testa partindo da planilha-modelo (tabelas e abas-base já prontas)
let tabelas = null;
if (process.env.MODELO) { const wm = XLSX0.read(require("fs").readFileSync(process.env.MODELO), {cellDates:true}); const {ExcelBackend: B0} = require("../app/excel-backend.js");
  for (const n in abasBase) abasBase[n] = XLSX0.utils.sheet_to_json(wm.Sheets[n], {header:1, raw:true, defval:""});
  tabelas = Object.entries(B0.SCH).map(([n, sc]) => { const g = XLSX0.utils.sheet_to_json(wm.Sheets[sc.aba], {header:1, raw:true, defval:""});
    assert.deepStrictEqual(g[0], sc.cols, "cabeçalho da aba " + sc.aba); return [n, sc.aba, sc.cols, g.slice(1)]; }); }
// GAS=1: testa o web app do Google (google/dist) com o Planilhas Google simulado
let M, B;
if (process.env.GAS) { const G = require("./mock-sheets").carregarGas(require("path").join(__dirname, "../google/dist"), abasBase); B = G.B; global.__G = G;
  M = {ops: G.M.ops, wb:{get tabs(){ const o = {}; G.M.abas.forEach(a => o[a.getName()] = {name:a.getName(), rows:{length: Math.max(0, a.getLastRow() - 1)}}); return o; }}}; }
else { M = criarExcel(abasBase, tabelas); global.Excel = M.Excel; B = require("../app/excel-backend.js").ExcelBackend; }
const {Logica} = require("../app/logica.js");
const XLSX = require("../app/lib/xlsx.full.min.js");
const arq = process.argv[2];
let ok = 0; const passo = (m) => { ok++; console.log("✔", m); };
const espera = async (p, re) => { try { await p; } catch(e) { assert.match(e.message, re); return; } throw new Error("deveria falhar: " + re); };

(async () => {
  assert.deepStrictEqual(await B.getEquipe(), []); passo("planilha vazia: sem equipe (primeiro acesso)");
  const cred = await B.setup("Felipe", "1234"); passo("administrador criado e tabelas criadas: " + Object.keys(M.wb.tabs).join(", "));
  await espera(B.setup("Outro", "9999"), /já foi criado/); passo("não cria 2º administrador pelo primeiro acesso");
  await espera(B.getData({nome:"Felipe", h:"x"}), /PIN/); passo("PIN errado é recusado");
  let D = await B.getData(cred); assert.strictEqual(D.admin, true); assert.strictEqual(D.alertaH, 4); assert.strictEqual(D.listas.status.length, 6); passo("getData: admin, alerta 4h, 6 status padrão");

  // cadastros a partir da planilha real (mesma regra da tela Cadastros → Importar planilha)
  const wbx = XLSX.read(require("fs").readFileSync(arq), {cellDates:true});
  const abas = wbx.SheetNames.map(n => ({nome:n, linhas: XLSX.utils.sheet_to_json(wbx.Sheets[n], {raw:true, defval:""})}));
  const IMP = {veic:{Placa:["PLACA","Placa"], Tipo:["TIPOVEÍCULO","Tipo veículo","Tipo"], Transportadora:["TRANSPORTADOR","Transportadora"]},
    sup:{Supervisor:["NM_SUPERVISOR","Supervisor"], Gerente:["NM_TATICO","Gerente"]}, item:{"Cd Item":["Cd Item","Código item"], "Descrição":["Nm Item","Descrição"], "Negócio":["NEGOCIO AGRUP","Negócio"]}};
  D = await B.getData(cred); assert.ok(D.listas.veic.length > 200); assert.ok(D.listas.transp.length > 20);
  assert.strictEqual(D.listas.ger.find(g => /BRUNO EYMARD/i.test(g[0]))[1], "Luiz Claudio Dias De Oliveira");
  passo(`abas-base lidas direto: ${D.listas.veic.length} veículos, ${D.listas.transp.length} transportadoras, ${D.listas.ger.length} gerentes com diretor`);
  const li = await B.listCad(cred, "item", ""); assert.ok(li.total > 16000); assert.strictEqual(li.origem[0], "base"); passo(`cadastro de itens mostra a aba BASE ITENS: ${li.total} itens`);
  // base Ravex
  const base = Logica.abaBase(abas); assert.strictEqual(base.nome, "BASE");
  const G = Logica.agruparBase(base.linhas);
  console.log("   base:", G.info, "viagens:", G.ts.length, "colunas achadas:", Object.entries(G.col).filter(x => x[1]).length + "/10");
  const r1 = await B.importarBase(cred, G.ts, G.info); console.log("   importação:", JSON.stringify(r1));
  assert.strictEqual(r1.novas, G.ts.length);
  D = await B.getData(cred);
  assert.strictEqual(D.viagens.length, G.ts.length);
  const nCli = G.ts.reduce((s, t) => s + t.clientes.length, 0);
  assert.strictEqual(D.viagens.reduce((s, v) => s + v.cls.length, 0), nCli); passo(`importação: ${D.viagens.length} viagens e ${nCli} clientes no painel`);
  assert.ok(D.ultImp > Date.now() - 6e4); passo("última importação gravada no Config");
  // confere uma viagem contra a base
  const vx = D.viagens.find(v => v.cls.length >= 3) || D.viagens[0], tx = G.ts.find(t => t.viagem === vx.v);
  const linhasV = base.linhas.filter(l => String(l["Identificador"]) === vx.v);
  const nfs = [...new Set(linhasV.map(l => Number(l["Número NF"])))].sort((a,b) => a-b);
  assert.strictEqual(Number(vx.nf1), nfs[0]); assert.strictEqual(Number(vx.nf2), nfs[nfs.length-1]); assert.strictEqual(vx.nfs, nfs.length);
  assert.strictEqual(vx.st, "Em rota"); assert.strictEqual(vx.cls[0].sq, 1);
  assert.strictEqual(Math.round(vx.kg), Math.round(linhasV.reduce((s,l) => s + (Number(l["Peso líquido"])||0), 0)));
  assert.ok(Math.abs(vx.ini - tx.inicio) < 1000, "início real preservado");
  passo(`viagem ${vx.v}: NF ${vx.nf1}/${vx.nf2} (${vx.nfs}), ${Math.round(vx.kg)} kg, ${vx.cls.length} clientes, início ${new Date(vx.ini).toLocaleString("pt-BR")}`);
  // negócio = item de maior peso; gerente = pelo supervisor
  const c1 = vx.cls[0], lc = linhasV.filter(l => String(l["Cliente"]).trim().toUpperCase() === c1.cli.toUpperCase()).sort((a,b) => b["Peso líquido"] - a["Peso líquido"])[0];
  console.log(`   cliente ${c1.cli}: item maior peso ${lc["Código item"]} → negócio ${c1.neg} (base diz ${lc["NEGÓCIO"]}) · supervisor ${lc["Supervisor"]} → gerente ${c1.ger} (base diz ${lc["GERENTE"]})`);
  const difNeg = [], difGer = [];
  D.viagens.forEach(v => v.cls.forEach(c => { const l = base.linhas.filter(l => String(l["Identificador"]) === v.v && String(l["Cliente"]).trim().toUpperCase() === c.cli.toUpperCase()).sort((a,b) => b["Peso líquido"] - a["Peso líquido"])[0];
    if (l["NEGÓCIO"] && Logica.norm(l["NEGÓCIO"]) !== Logica.norm(c.neg)) difNeg.push([v.v, c.cli, c.neg, l["NEGÓCIO"]]);
    if (l["GERENTE"] && Logica.norm(l["GERENTE"]) !== Logica.norm(c.ger)) difGer.push([v.v, c.cli, c.ger, l["GERENTE"]]); }));
  console.log(`   comparação com as fórmulas da planilha: negócio diferente em ${difNeg.length} de ${nCli}, gerente diferente em ${difGer.length} de ${nCli}`);
  if (difNeg.length) console.log("   ex. negócio:", JSON.stringify(difNeg.slice(0,3)));
  if (difGer.length) console.log("   ex. gerente:", JSON.stringify(difGer.slice(0,3)));
  console.log("   pendências:", JSON.stringify(r1.pend), "· gerentes no cadastro:", D.listas.ger.length, "· negócios:", D.listas.neg.map(x => x[0]).join(", "));

  // negócio/gerente principal = maior peso da carga inteira (1º da lista)
  { let ruins = 0; D.viagens.forEach(v => { const ls = base.linhas.filter(l => String(l["Identificador"]) === v.v), pn = {};
      ls.forEach(l => { const n = Logica.norm(l["NEGÓCIO"]); if (n) pn[n] = (pn[n] || 0) + (Number(l["Peso líquido"]) || 0); });
      const top = Object.keys(pn).sort((a,b) => pn[b] - pn[a])[0]; if (top && Logica.norm(v.negs[0]) !== top) ruins++; });
    assert.strictEqual(ruins, 0); passo("negócio principal (1º da lista) = negócio de maior peso da carga em todas as viagens"); }
    // complemento tem prioridade sobre a aba-base
  const cx = vx.cls[0];
  await B.saveCad(cred, "sup", {Supervisor: base.linhas.find(l => String(l["Identificador"]) === vx.v)["Supervisor"], Gerente:"GERENTE COMPLEMENTO"}, "");
  D = await B.getData(cred); assert.strictEqual(D.viagens.find(x => x.v === vx.v).cls.find(c => c.k === cx.k).ger, "GERENTE COMPLEMENTO");
  passo("complemento Supervisor → gerente vale mais que a ESTRUTURA COMERCIAL (reaplicado nas viagens)");
  await B.delCad(cred, "sup", base.linhas.find(l => String(l["Identificador"]) === vx.v)["Supervisor"]); await B.reaplicar();
  await espera(B.delCad(cred, "veic", D.listas.veic.find(x => x[0] !== "ABC1D23")[0]), /vem da aba BASE VE/); passo("registro da aba-base não é excluído pelo app (só complementado)");
  // chegada / saída
  const agora = Date.now(), k1 = vx.cls[0].k, k2 = vx.cls[1].k;
  await espera(B.registrar(cred, k1, {saida: agora}, ""), /chegada antes/); passo("saída sem chegada é recusada");
  await espera(B.registrar(cred, k1, {chegada: agora + 36e5}, ""), /futuro/); passo("horário futuro é recusado");
  let r = await B.registrar(cred, k1, {chegada: agora - 5*36e5}, "portaria cheia"); assert.strictEqual(r.chgPor, "Felipe"); assert.match(r.obs, /Felipe: portaria cheia/);
  D = await B.getData(cred); let v = D.viagens.find(x => x.v === vx.v); assert.strictEqual(v.st, "Aguardando descarga"); passo("chegada registrada → status automático 'Aguardando descarga'");
  await espera(B.registrar(cred, k1, {saida: agora - 6*36e5}, ""), /antes da chegada/); passo("saída antes da chegada é recusada");
  r = await B.registrar(cred, k1, {saida: agora - 2*36e5}, ""); D = await B.getData(cred); v = D.viagens.find(x => x.v === vx.v); assert.strictEqual(v.st, "Em rota"); passo("saída do 1º cliente → volta para 'Em rota'");
  r = await B.registrar(cred, k1, {chegada:"", saida:""}, "chegada apagada"); assert.strictEqual(r.chg, null); assert.strictEqual(r.sai, null); assert.strictEqual(r.chgPor, "");
  await B.registrar(cred, k1, {chegada: agora - 5*36e5}, ""); r = await B.registrar(cred, k1, {saida: agora - 2*36e5}, ""); passo("limpar chegada (e saída) do cliente e lançar de novo");
  await B.editarViagem(cred, vx.v, {placa:"abc1d23", transp:"Transp Teste", status:"Retido", negs:["IN NATURA","ALIM. PREP."], gers:["G1","G2"]});
  await B.registrar(cred, k2, {chegada: agora - 1*36e5}, "");
  D = await B.getData(cred); v = D.viagens.find(x => x.v === vx.v);
  assert.strictEqual(v.st, "Retido"); assert.deepStrictEqual(v.negs, ["IN NATURA","ALIM. PREP."]); assert.strictEqual(v.pl, "ABC1D23"); passo("edição: status manual 'Retido' não é trocado pelo automático; negócios múltiplos gravados");
  await B.editarViagem(cred, vx.v, {status:"Retido", vd:350.5}); D = await B.getData(cred); assert.strictEqual(D.viagens.find(x => x.v === vx.v).vd, 350.5);
  await B.editarViagem(cred, vx.v, {status:"Retido", vd:400}); D = await B.getData(cred); assert.strictEqual(D.viagens.find(x => x.v === vx.v).vd, 400);
  { // valor salvo por placa: outra viagem da mesma placa herda; ajuste só da viagem (padrao:false) não muda a placa
    const pl = D.viagens.find(x => x.v === vx.v).pl, outra = D.viagens.find(x => x.v !== vx.v && !x.vd);
    if (pl && outra) {
      await B.editarViagem(cred, outra.v, {placa:pl}); D = await B.getData(cred);
      let o = D.viagens.find(x => x.v === outra.v); assert.strictEqual(o.vd, 400); assert.strictEqual(o.vdPl, true); assert.strictEqual(D.vpl[pl.toUpperCase()], 400);
      await B.editarViagem(cred, outra.v, {vd:500, padrao:false}); D = await B.getData(cred);
      o = D.viagens.find(x => x.v === outra.v); assert.strictEqual(o.vd, 500); assert.strictEqual(o.vdPl, false); assert.strictEqual(D.vpl[pl.toUpperCase()], 400);
      console.log("ok valor por placa");
    } else console.log("AVISO: sem placa para testar valor por placa");
  }
  passo("valor da diária gravado na tabela tDiarias e atualizado na 2ª edição");
  // reimportação não sobrescreve campos editados
  const r2 = await B.importarBase(cred, G.ts, G.info); assert.strictEqual(r2.novas, 0); assert.strictEqual(r2.clientesNovos, 0, "reimportação duplicou clientes"); assert.strictEqual(r2.atualizadas, G.ts.length);
  D = await B.getData(cred); v = D.viagens.find(x => x.v === vx.v);
  assert.strictEqual(v.pl, "ABC1D23"); assert.strictEqual(v.tr, "Transp Teste"); assert.strictEqual(v.st, "Retido"); assert.ok(v.cls[0].sai && v.cls[1].chg);
  passo("reimportação: 0 novas, horários/placa/transportadora/status editados mantidos");
  // finalizar
  for (const c of v.cls) { if (!c.chg) await B.registrar(cred, c.k, {chegada: agora - 30*6e4}, ""); }
  D = await B.getData(cred); v = D.viagens.find(x => x.v === vx.v);
  let fin;
  for (const c of v.cls.filter(c => !c.sai)) fin = await B.registrar(cred, c.k, {saida: agora}, "");
  assert.strictEqual(fin.finalizada, true);
  D = await B.getData(cred); assert.ok(!D.viagens.some(x => x.v === vx.v)); assert.strictEqual(D.viagens.length, G.ts.length - 1); passo("saída do último cliente → viagem sai do painel");
  let H = await B.getHistorico(cred, vx.v); assert.strictEqual(H.length, 1); assert.strictEqual(H[0].cls, vx.cls.length); assert.strictEqual(H[0].vd, 400); assert.ok(H[0].chg); assert.strictEqual(typeof H[0].dias, "number"); passo("viagem aparece no histórico (busca pela viagem), com chegada, valor da diária e diárias");
  H = await B.getHistorico(cred, vx.cls[0].cli.slice(0, 8)); assert.ok(H.some(h => h.v === vx.v)); passo("histórico: busca pelo cliente");
  const r3 = await B.importarBase(cred, G.ts, G.info); assert.strictEqual(r3.jaFinalizadas, 1); D = await B.getData(cred); assert.ok(!D.viagens.some(x => x.v === vx.v)); passo("reimportação: viagem finalizada NÃO volta");
  const ex = await B.getExport(cred, {de: agora - 864e5, ate: agora, andamento:false}); assert.strictEqual(ex.length, vx.cls.length); assert.ok(ex[0][19] > 0); passo(`exportação: ${ex.length} linhas, horas no cliente ${ex[0][19].toFixed(2)}`);
  const exA = await B.getExport(cred, {de: agora - 864e5, ate: agora, andamento:true}); assert.ok(exA.length > ex.length); passo("exportação incluindo em andamento");
  await B.desarquivar(cred, vx.v); D = await B.getData(cred); v = D.viagens.find(x => x.v === vx.v);
  assert.ok(v); assert.strictEqual(v.cls.filter(c => !c.sai).length, 1); assert.strictEqual(v.st, "Aguardando descarga"); H = await B.getHistorico(cred, vx.v); assert.strictEqual(H.length, 0);
  passo("reabrir: volta ao painel com o último cliente sem saída");
  // cadastros
  await B.saveCad(cred, "veic", {Placa:"abc1d23", Tipo:"truck", Transportadora:"Transp Teste"}, "");
  D = await B.getData(cred); v = D.viagens.find(x => x.v === vx.v); assert.strictEqual(v.tp, "TRUCK"); assert.ok(D.listas.transp.includes("Transp Teste")); passo("cadastrar placa: tipo aparece na viagem e transportadora entra no cadastro");
  await espera(B.saveCad(cred, "veic", {Placa:"ABC1D23", Tipo:"X", Transportadora:""}, ""), /já cadastrado/); passo("placa duplicada é recusada");
  const lc2 = await B.listCad(cred, "item", "COSTELA"); assert.ok(lc2.achados > 0); passo(`busca no cadastro de itens: ${lc2.achados} de ${lc2.total}`);
  await B.saveCad(cred, "eq", {Nome:"Operador Um", PIN:"4321", Perfil:"Operador"}, "");
  const op = {nome:"Operador Um", h: await B.hash("Operador Um", "4321")}; const Dop = await B.getData(op); assert.strictEqual(Dop.admin, false);
  await B.importarBase(op, G.ts, G.info); await B.saveCad(op, "item", {"Cd Item":"1", "Descrição":"Teste", "Negócio":"KIT"}, ""); await B.delCad(op, "item", "1");
  await espera(B.saveCad(op, "eq", {Nome:"Fulano", PIN:"1", Perfil:"Operador"}, ""), /administradores/); passo("operador importa base e mexe em itens, mas não na equipe");
  await B.saveCad(op, "transp", {Transportadora:"Nova Transp"}, ""); passo("operador cadastra transportadora");
  await B.saveCad(cred, "eq", {Nome:"Visitante", PIN:"1111", Perfil:"Visitante"}, "");
  const vi = {nome:"Visitante", h: await B.hash("Visitante", "1111")}, Dvi = await B.getData(vi);
  assert.strictEqual(Dvi.visitante, true); assert.strictEqual(Dvi.admin, false); assert.ok(Dvi.viagens.length > 0);
  const kv = Dvi.viagens[0].cls[0].k;
  for (const p of [B.registrar(vi, kv, {chegada: Date.now() - 36e5}, ""), B.editarViagem(vi, Dvi.viagens[0].v, {placa:"X", transp:"", status:"", negs:[], gers:[]}),
    B.importarBase(vi, G.ts, G.info), B.getHistorico(vi, ""), B.listCad(vi, "veic", ""), B.saveCad(vi, "transp", {Transportadora:"Y"}, ""), B.delCad(vi, "transp", "Nova Transp")])
    await espera(p, /Visitante só pode consultar/);
  assert.strictEqual((await B.getData(cred)).visitante, false);
  await espera(B.saveCad(cred, "eq", {Nome:"Z", PIN:"1", Perfil:"Chefe"}, ""), /Visitante/); passo("visitante vê o painel, mas não lança, não edita, não importa nem mexe em cadastros");
  await B.delCad(cred, "transp", "Nova Transp"); passo("excluir cadastro");
  await espera(B.delCad(cred, "eq", "Felipe"), /próprio/); passo("não exclui o próprio usuário");
  await B.saveConfig(cred, {alertaH: 6}); D = await B.getData(cred); assert.strictEqual(D.alertaH, 6); passo("parâmetro de alerta salvo");
  // viagem sem placa entra com alerta
  const semP = G.ts.filter(t => !t.placa).length; console.log("   viagens sem placa na base:", semP);
  if (process.env.GAS) { const c = global.__G.ctx;
    assert.throws(() => c.api("reaplicar", []), /não permitida/); assert.throws(() => c.api("exportarParaAba", ["x", [], []]), /não permitida/);
    for (let i = 0; i < 5; i++) assert.throws(() => c.api("getData", [{nome:"Felipe", h:"errado"}]), /PIN/);
    assert.throws(() => c.api("getData", [cred]), /15 minutos/); global.__cache = {}; c.api("getData", [cred]);
    passo("web app: funções internas bloqueadas; 5 PINs errados bloqueiam o nome por 15 min"); }
  console.log(`\nTODOS OS ${ok} TESTES PASSARAM · operações no Excel simulado: ${M.ops()} · linhas: ` + Object.values(M.wb.tabs).map(t => t.name + "=" + t.rows.length).join(" "));
})().catch(e => { console.error("✘ FALHOU:", e); process.exit(1); });
