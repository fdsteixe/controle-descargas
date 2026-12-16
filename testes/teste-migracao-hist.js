/* Planilha antiga (Hist_Viagens com 16 colunas): o suplemento acrescenta Chegada no cliente, Valor diária e Custo total
   e preenche as viagens que já estavam no histórico. Uso: node testes/teste-migracao-hist.js */
const assert = require("assert"), {criarExcel} = require("./mock-excel");
(async () => {
  const B0 = require("../app/excel-backend.js").ExcelBackend, SCH = B0.SCH, VC16 = SCH.tHistViagens.cols.slice(0, 16);
  const ser = ms => { const d = new Date(ms); return (d.getTime() - d.getTimezoneOffset()*6e4)/864e5 + 25569; };
  const t0 = Date.UTC(2026, 11, 10, 12), h = 36e5, pin = await B0.hash("Felipe", "1234");
  const tabelas = Object.entries(SCH).map(([n, sc]) => [n, sc.aba, n === "tHistViagens" ? VC16 : sc.cols, []]);
  const set = (n, rows) => tabelas.find(x => x[0] === n)[3] = rows;
  set("tEquipe", [["Felipe", pin, "Administrador"]]);
  set("tHistViagens", [["V1","ABC1D23","","Transp","op","IN NATURA","G1","Finalizada","","1","2",2,100,ser(t0),ser(t0),ser(t0 + 80*h)],
                       ["V2","XYZ9A88","","Transp","op","KIT","G2","Finalizada","","3","3",1,50,ser(t0),ser(t0),ser(t0 + 10*h)]]);
  set("tHistClientes", [["V1|1","V1",1,"Cli A","","","","",1,50,ser(t0 + 2*h),ser(t0 + 30*h),"","",""],   // 28h → 1 diária
                        ["V1|2","V1",2,"Cli B","","","","",1,50,ser(t0 + 31*h),ser(t0 + 80*h),"","",""],  // 49h → 2 diárias
                        ["V2|1","V2",1,"Cli C","","","","",1,50,ser(t0 + 5*h),ser(t0 + 10*h),"","",""]]);
  set("tDiarias", [["V1", 300, "Felipe", ""]]);
  const M = criarExcel({}, tabelas); global.Excel = M.Excel;
  delete require.cache[require.resolve("../app/excel-backend.js")]; const B = require("../app/excel-backend.js").ExcelBackend;
  await B.getData({nome:"Felipe", h:pin});
  const t = M.wb.tabs.tHistViagens; assert.deepStrictEqual(t.cols, SCH.tHistViagens.cols);
  const r1 = t.rows[0], r2 = t.rows[1];
  assert.ok(Math.abs(r1[16] - ser(t0 + 2*h)) < 1e-6); assert.strictEqual(r1[17], 300); assert.strictEqual(r1[18], 900);
  assert.ok(Math.abs(r2[16] - ser(t0 + 5*h)) < 1e-6); assert.strictEqual(r2[17], ""); assert.strictEqual(r2[18], "");
  await B.getData({nome:"Felipe", h:pin}); assert.strictEqual(t.cols.length, 19);
  console.log("OK: colunas acrescentadas no histórico antigo e preenchidas (V1: 1ª chegada, R$ 300 × 3 diárias = R$ 900; V2 sem valor)");
})().catch(e => { console.error("FALHOU", e); process.exit(1); });
