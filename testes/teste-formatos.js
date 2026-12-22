/* Base Ravex em .csv e .xls (tabela HTML em Windows-1252) + entrega única por cliente/bairro + viagem apagada à mão.
   Uso: node testes/teste-formatos.js <Controle_Descargas.xlsx> */
const assert = require("assert"), fs = require("fs");
const {criarExcel} = require("./mock-excel");
const XLSX = require("../app/lib/xlsx.full.min.js");
const {Logica} = require("../app/logica.js");
const wb0 = XLSX.read(fs.readFileSync(process.argv[2]), {cellDates:true});
const abasBase = {}; ["ESTRUTURA COMERCIAL","BASE ITENS","BASE VEÍCULOS"].forEach(n => abasBase[n] = XLSX.utils.sheet_to_json(wb0.Sheets[n], {header:1, raw:true, defval:""}));
const M = criarExcel(abasBase, null); global.Excel = M.Excel;
const B = require("../app/excel-backend.js").ExcelBackend;
let ok = 0; const passo = m => { ok++; console.log("✔", m); };

const CAB = ["Identificador","Cliente","Número NF","Código item","Descrição item","Placa","Transportadora","Supervisor","Operador","Peso total liquido","Início real","Fim real","Bairro","Status NF"];
const L = [
  ["90000001","TORRE E CIA SUPERMERCADOS S A","3071731","208649","CARNE","ABC1D23","Seara","FELIPE BARRETO PINTO","ARIANE KNUPP","1.270,080","22/12/2026 08:05","","COELHO NETO","A entregar"],
  ["90000001","TORRE E CIA SUPERMERCADOS S A","3071732","137739","EMPANADO","ABC1D23","Seara","FELIPE BARRETO PINTO","ARIANE KNUPP","400,000","22/12/2026 08:05","","COELHO NETO","A entregar"],
  ["90000001","TORRE  E CIA SUPERMERCADOS S.A.","3071733","208649","CARNE","ABC1D23","Seara","FELIPE BARRETO PINTO","ARIANE KNUPP","29,920","22/12/2026 08:05","","Coelho Neto","A entregar"],
  ["90000001","MERCADO SÃO JOSÉ LTDA","3071734","208649","CARNE","ABC1D23","Seara","FELIPE BARRETO PINTO","ARIANE KNUPP","100,000","22/12/2026 08:05","","PILARES","A entregar"],
  ["90000001","MERCADO SÃO JOSÉ LTDA","3071735","208649","CARNE","ABC1D23","Seara","FELIPE BARRETO PINTO","ARIANE KNUPP","50,500","22/12/2026 08:05","","MEIER","A entregar"],
  ["90000002","ATACADAO S A","3071740","208649","CARNE","","Seara","FELIPE BARRETO PINTO","PUXE","2000,000","","","CENTRO","A entregar"]];
const csv = "\uFEFF" + [CAB].concat(L).map(r => r.map(x => `"${x}"`).join(";")).join("\r\n");
const html = `<html><head><meta http-equiv="Content-Type" content="text/html; charset=windows-1252"></head><body><table><tr>${CAB.map(x => `<th>${x}</th>`).join("")}</tr>${L.map(r => `<tr>${r.map(x => `<td>${x}</td>`).join("")}</tr>`).join("")}</table></body></html>`;
const ab = b => b.buffer.slice(b.byteOffset, b.byteOffset + b.length);
const ler = buf => { const wb = Logica.abrirPlanilha(XLSX, buf); return wb.SheetNames.map(n => ({nome:n, linhas:XLSX.utils.sheet_to_json(wb.Sheets[n], {raw:true, defval:""})})); };

(async () => {
  const gs = {};
  for (const [nome, buf] of [["csv", ab(Buffer.from(csv, "utf8"))], ["xls", ab(Buffer.from(html, "latin1"))], ["csv-ansi", ab(Buffer.from(csv.slice(1), "latin1"))]]) {
    const aba = Logica.abaBase(ler(buf)); assert.ok(aba, nome + ": aba da base não achada");
    const G = Logica.agruparBase(aba.linhas); gs[nome] = G;
    ["viagem","cliente","nf","item","placa","supervisor","operador","peso","inicio","bairro"].forEach(k => assert.ok(G.col[k], `${nome}: coluna ${k} não achada`));
    const t = G.ts.find(x => x.viagem === "90000001");
    assert.strictEqual(t.peso, 1850.5, nome + ": peso com vírgula");
    assert.strictEqual(t.nfs, 5); assert.strictEqual(t.nf1, "3071731"); assert.strictEqual(t.nf2, "3071735");
    assert.strictEqual(new Date(t.inicio).getHours(), 8); assert.strictEqual(new Date(t.inicio).getDate(), 22);
    assert.deepStrictEqual(t.clientes.map(c => c.cliente), ["TORRE E CIA SUPERMERCADOS S A", "MERCADO SÃO JOSÉ LTDA (PILARES)", "MERCADO SÃO JOSÉ LTDA (MEIER)"], nome + ": entregas");
    assert.strictEqual(t.clientes[0].nfs, 3); assert.strictEqual(t.clientes[0].peso, 1700);
    passo(`${nome}: colunas achadas, peso 1.850,5 kg, início 22/12 08:05, Torre (3 NFs) = 1 entrega, mesmo cliente em 2 bairros = 2 entregas`);
  }
  assert.deepStrictEqual(gs.csv.ts, gs.xls.ts); passo("CSV e XLS dão exatamente o mesmo resultado");

  const cred = await B.setup("Felipe", "1234");
  const G = gs.xls; let r = await B.importarBase(cred, G.ts, G.info); assert.strictEqual(r.clientesNovos, 4);
  r = await B.importarBase(cred, gs.csv.ts, gs.csv.info); assert.strictEqual(r.novas, 0); assert.strictEqual(r.clientesNovos, 0);
  passo("importar o XLS e depois o CSV: 0 clientes novos (não duplica)");
  // alguém apaga a linha da viagem na aba Viagens (os clientes ficam) e importa de novo
  const tv = M.wb.tabs.tViagens, i = tv.rows.findIndex(x => String(x[0]) === "90000001"); tv.rows.splice(i, 1);
  r = await B.importarBase(cred, G.ts, G.info); assert.strictEqual(r.novas, 1); assert.strictEqual(r.clientesNovos, 0);
  let D = await B.getData(cred), v = D.viagens.find(x => x.v === "90000001"); assert.strictEqual(v.cls.length, 3);
  assert.strictEqual(M.wb.tabs.tClientes.rows.filter(x => String(x[1]) === "90000001").length, 3);
  passo("viagem apagada à mão e importada de novo: reaproveita os 3 clientes, sem duplicar");
  // planilha que já tem clientes repetidos (versão antiga): painel mostra 1 vez e a importação apaga as sobras
  const tc = M.wb.tabs.tClientes, j = tc.rows.findIndex(x => String(x[1]) === "90000001");
  tc.rows.push(tc.rows[j].slice(), tc.rows[j].slice());
  D = await B.getData(cred); v = D.viagens.find(x => x.v === "90000001"); assert.strictEqual(v.cls.length, 3);
  r = await B.importarBase(cred, G.ts, G.info); assert.strictEqual(r.clientesNovos, 0); assert.strictEqual(r.duplicadosApagados, 2);
  assert.strictEqual(tc.rows.filter(x => String(x[1]) === "90000001").length, 3);
  passo("clientes repetidos de antes: aparecem 1 vez no painel e a importação apaga as 2 sobras");
  // chave antiga (sem bairro) é reconhecida
  const k = tc.rows.findIndex(x => /^90000001\|TORRE/.test(x[0])); tc.rows[k][0] = "90000001|TORRE E CIA SUPERMERCADOS S A";
  r = await B.importarBase(cred, G.ts, G.info); assert.strictEqual(r.clientesNovos, 0); assert.ok(/COELHO NETO/.test(tc.rows[k][0]));
  passo("linha gravada pela versão anterior (chave sem bairro) é reconhecida e atualizada");
  console.log(`\nTODOS OS ${ok} TESTES PASSARAM`);
})().catch(e => { console.error("FALHOU:", e); process.exit(1); });
