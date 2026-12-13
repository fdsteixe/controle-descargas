/* Teste da limpeza do histórico no Google (google/src/Codigo.gs). Rode: node testes/teste-limpeza-google.js */
const fs=require("fs"),vm=require("vm"),assert=require("assert");
function Sheet(nome,g){ return { g, getName:()=>nome, getLastRow:()=>g.length, getLastColumn:()=>Math.max(...g.map(l=>l.length)),
  getRange:(r,c,nr,nc)=>({ getValues:()=>g.slice(r-1,r-1+nr).map(l=>l.slice(c-1,c-1+nc)),
    setValues:v=>v.forEach((l,k)=>l.forEach((x,j)=>{ g[r-1+k][c-1+j]=x; })),
    clearContent:()=>{ for(let k=r-1;k<r-1+nr;k++) for(let j=c-1;j<c-1+nc;j++) g[k][j]=""; } }),
  deleteRows:(r,n)=>{ g.splice(r-1,n); } }; }
const D=(d,h=12)=>new Date(Date.UTC(2026,11,13,h+3)-d*864e5);
const VC=["Viagem","Placa","Finalizada em"], CC=["Chave","Viagem","Cliente"];
function montar(log){ const sh={
  Hist_Viagens:Sheet("Hist_Viagens",[VC,["1","A",D(40)],["2","B",D(31)],["3","C",D(10)],["4","D",""]]),
  Hist_Clientes:Sheet("Hist_Clientes",[CC,["1|1","1","X"],["1|2","1","Y"],["2|1","2","Z"],["3|1","3","W"],["9|1","9","sem viagem"]]) };
  if(log) sh.Copia_Excel=Sheet("Copia_Excel",[["Data","Mensagem"]].concat(log)); return sh; }
let sheets; const ctx={ console, SpreadsheetApp:{getActive:()=>({getSheetByName:n=>sheets[n]})}, CacheService:{getScriptCache:()=>({get:()=>null,put:()=>{}})} };
vm.createContext(ctx); vm.runInContext(fs.readFileSync("google/src/Codigo.gs","utf8")+";this.limparHistorico=limparHistorico;this.msDe=msDe;",ctx);
const agora=D(0).getTime();
sheets=montar(null); let r=ctx.limparHistorico(agora); assert.strictEqual(r.apagadas,0); console.log("sem log:",r.motivo);
assert.strictEqual(ctx.msDe("13/12/2026 12:00"),D(0).getTime());
sheets=montar([["13/12/2026 11:00","ok"]]); r=ctx.limparHistorico(agora); console.log(r);
assert.strictEqual(r.apagadasViagens,2); assert.strictEqual(r.apagadasClientes,3);
assert.deepStrictEqual(sheets.Hist_Viagens.g.map(l=>l[0]),["Viagem","3","4"]); assert.deepStrictEqual(sheets.Hist_Clientes.g.map(l=>l[0]),["Chave","3|1","9|1"]);
// última cópia antiga (fluxo parado há 35 dias): só apaga o que terminou 1 dia antes dela
sheets=montar([[D(35),"ok"]]); r=ctx.limparHistorico(agora); assert.strictEqual(r.apagadasViagens,1); assert.deepStrictEqual(sheets.Hist_Viagens.g.map(l=>l[0]),["Viagem","2","3","4"]);
// tudo velho: deixa 1 linha vazia
sheets=montar([[D(0),"ok"]]); sheets.Hist_Viagens.g.splice(3); sheets.Hist_Clientes.g.splice(4); r=ctx.limparHistorico(agora);
assert.strictEqual(sheets.Hist_Viagens.g.length,2); assert.strictEqual(sheets.Hist_Viagens.g[1].join(""),""); assert.strictEqual(sheets.Hist_Clientes.g.length,2);
console.log("TODOS OK");
