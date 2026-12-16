/* Teste dos scripts do painel (Power Automate). Compile antes (ver testes/README ou o histórico do projeto). Uso: node testes/teste-painel-comercial.js /tmp/pc */
const fs=require("fs"),vm=require("vm"),assert=require("assert"),path=require("path"),dir=process.argv[2]||"/tmp/pc";
const nada=new Proxy(function(){},{get:(t,k)=>k==="then"?undefined:nada,apply:()=>nada});
const ES={HorizontalAlignment:{left:"Left",right:"Right",center:"Center"},ConditionalFormatType:{cellValue:"CellValue",custom:"Custom"},ConditionalCellValueOperator:{between:"Between",greaterThanOrEqual:"GreaterThanOrEqual"}};
const load=f=>{const c={ExcelScript:ES,console}; vm.createContext(c); vm.runInContext(fs.readFileSync(path.join(dir,f,f+".js"),"utf8")+";this.main=main;",c); return c.main;};
function tabela(cab,linhas){ let L=linhas.map(l=>l.slice()); const formulas={};
  const t={cab,get L(){return L},formulas, getHeaderRowRange:()=>({getValues:()=>[cab],getFormat:()=>nada}), getRowCount:()=>L.length,
    getRangeBetweenHeaderAndTotal:()=>{ if(!L.length) throw new Error("sem linhas"); return {getValues:()=>L.map(l=>l.slice()),getFormat:()=>nada}; },
    deleteRowsAt:(i,n)=>{L.splice(i,n);}, addRows:(i,v)=>{ assert(i===-1||i===undefined); v.forEach(x=>{assert.strictEqual(x.length,cab.length); L.push(x.slice());}); },
    getColumnByName:n=>{ const j=cab.indexOf(n); if(j<0) return undefined; return {getRangeBetweenHeaderAndTotal:()=>({setFormula:f=>{formulas[n]=f;},getEntireColumn:()=>nada,getFormat:()=>nada,clearAllConditionalFormats(){},addConditionalFormat:()=>nada})}; },
    setName:()=>{}, setPredefinedTableStyle:()=>{}, getAutoFilter:()=>({clearCriteria(){t.filtroLimpo=(t.filtroLimpo||0)+1;}}) }; return t; }
const VC=["Viagem","Placa","Tipo veículo","Transportadora","Operador","Negócios","Gerentes","Status","Status manual","NF primeira","NF última","Qtd NFs","Peso líquido","Início real","Atualizado em","Finalizada em"];
const CC=["Chave","Viagem","Seq","Cliente","Negócio","Gerente","Supervisor","Item principal","Qtd NFs","Peso líquido","Chegada","Saída","Chegada por","Saída por","Obs"];
const v=(id,pl,tr,st)=>{const l=Array(VC.length).fill("");l[0]=id;l[1]=pl;l[3]=tr;l[7]=st;return l;};
const c=(id,cli,ng,gr,ch,sa)=>{const l=Array(CC.length).fill("");l[0]=id+"|"+cli;l[1]=id;l[3]=cli;l[4]=ng;l[5]=gr;l[10]=ch;l[11]=sa;return l;};
const tV=tabela(VC,[v("100","ABC1D23","WDR","Aguardando descarga"),v("200","XYZ9K88","Rota Sul","Em rota"),["","","","","","","","","","","","","","","",""]]);
const tC=tabela(CC,[c("100","Atacadão","IN NATURA","Bruno",46000.5,""),c("100","Assaí","IN NATURA","Bruno",46000.2,46000.4),c("200","Guanabara","M. LEVE","",45999.1,""),c("300","Sem viagem","X","Y","",""),Array(15).fill("")]);
const wbBanco={getTable:n=>({tClientes:tC,tViagens:tV})[n]};
const dados=load("Dados para Painel Comercial")(wbBanco); const D=JSON.parse(dados);
assert.strictEqual(D.linhas.length,2); assert.deepStrictEqual(D.linhas[0],["100","ABC1D23","WDR","Atacadão","IN NATURA","Bruno","Aguardando descarga",46000.5]);
assert.strictEqual(D.linhas[1][5],""); assert(/^\d\d\/\d\d\/\d{4} \d\d:\d\d$/.test(D.atualizado)); assert(!/PIN|CPF/.test(dados)); console.log("✔ dados da planilha-banco:", dados);
// arquivo do comercial
const sheets={}, tables={}; let slicers=[];
const mkWs=n=>{ const cells={}; const ws={name:n,cells,getName:()=>n, setPosition(){},setShowGridlines(){},setTabColor(){},delete(){delete sheets[n];},getUsedRange:()=>undefined,
  getRange:a=>({setValue:x=>{cells[a]=x;},setFormula:x=>{cells[a]=x;},getFormat:()=>nada,setNumberFormat(){},setColumnHidden(){},getOffsetRange:()=>({setNumberFormat(){},setFormula:x=>{cells[a+"+1"]=x;},getFormat:()=>nada}),getResizedRange:()=>({getFormat:()=>nada}),addConditionalFormat:()=>nada}),
  getRangeByIndexes:(r,c2,nr,nc)=>({getFormat:()=>nada,setValues:v=>{ ws.hdr=v[0]; }}),
  addTable:(r,h)=>{ const t=tabela(ws.hdr,[]); tables.tPainel=t; return t; } }; sheets[n]=ws; return ws; };
mkWs("Planilha1");
const wbP={getWorksheet:n=>sheets[n],addWorksheet:mkWs,getTable:n=>tables[n],getWorksheets:()=>Object.values(sheets),getSlicers:()=>slicers,addSlicer:(t,f,ws)=>{assert(t.cab.includes(f),f); const s=Object.assign({f},{setLeft(){},setTop(){},setWidth(){},setHeight(){},setCaption(x){s.cap=x;},clearFilters(){s.limpo=(s.limpo||0)+1;}}); slicers.push(s); return s;}};
const atualizar=load("Atualizar Painel Comercial");
let r=atualizar(wbP,dados); console.log("✔",r);
const T=tables.tPainel; assert.strictEqual(T.L.length,2); assert.strictEqual(T.L[0][0],"200"); assert.strictEqual(T.L[0][5],"(sem gerente)"); assert.strictEqual(slicers.length,4);
assert(!sheets.Planilha1,"planilha vazia padrão removida"); assert.match(T.formulas["Faixa"],/Em diária/); assert.match(sheets.Painel.cells.B3,/2 veículo/);
r=atualizar(wbP,JSON.stringify({atualizado:"x",linhas:[]})); assert.strictEqual(T.L.length,0); assert.strictEqual(slicers.length,4,"não recria filtros");
r=atualizar(wbP,dados); assert.strictEqual(T.L.length,2); console.log("✔ 2ª e 3ª execução trocam só as linhas");
assert.throws(()=>atualizar(wbP,"lixo"),/não é o resultado/);
// painel da equipe (só garante que roda e grava as fórmulas)
const sheetsB={}; const wbB={getTable:n=>({tClientes:tC,tViagens:tV})[n],getWorksheet:n=>sheetsB[n],addWorksheet:n=>{const ws=mkWs(n); sheetsB[n]=ws; ws.getRange=a=>({setValue:x=>{ws.cells[a]=x;},setValues:x=>{ws.cells[a]=x;},setFormula:x=>{ws.cells[a]=x;},getFormat:()=>nada,setNumberFormat(){},setColumnHidden(){},getDataValidation:()=>({setRule:x=>{ws.cells[a+"dv"]=x;}}),getOffsetRange:()=>({setNumberFormat(){},setFormula:x=>{ws.cells[a+"+1"]=x;},getFormat:()=>nada}),getResizedRange:()=>({getFormat:()=>nada}),addConditionalFormat:()=>nada,select(){}}); return ws;}};
r=load("Criar Painel Equipe")(wbB); console.log("✔",r); const P=sheetsB.Painel.cells;
assert.match(P.B12,/^=LET\(/); assert.strictEqual(P["C5dv"].list.source,"=$AA$1#");
const par=s=>{let n=0;for(const ch of s.replace(/"[^"]*"/g,"")){if(ch==="(")n++;if(ch===")")n--;assert(n>=0);}return n;};
Object.entries(P).filter(([k,x])=>typeof x==="string"&&x.startsWith("=")).forEach(([k,x])=>assert.strictEqual(par(x),0,"parênteses em "+k));
console.log("✔ fórmulas com parênteses equilibrados:", Object.keys(P).filter(k=>typeof P[k]==="string"&&P[k].startsWith("=")).join(", "));
console.log("TODOS OK");
