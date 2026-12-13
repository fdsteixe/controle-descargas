/* Teste do script "Historico Descargas" (Power Automate). Rode: npx tsc --strict --target es2019 --lib es2019 --outDir /tmp/hist-pa testes/excelscript-min.d.ts "power-automate/Historico Descargas.ts" && mv "/tmp/hist-pa/Historico Descargas.js" /tmp/hist-pa/hist.js && node testes/teste-historico-pa.js */
const fs=require("fs"),vm=require("vm"),assert=require("assert");
function mkWb(){ const sheets={}, tables={};
  function rng(g,r0,c0,nr,nc){ return {getValues(){const o=[];for(let r=0;r<nr;r++){const x=[];for(let c=0;c<nc;c++)x.push((g[r0+r]||[])[c0+c]??"");o.push(x);}return o;},
    setValues(v){ assert.strictEqual(v.length,nr); v.forEach((row,r)=>{assert.strictEqual(row.length,nc); g[r0+r]=g[r0+r]||[]; row.forEach((y,c)=>{assert(y!==undefined&&y!==null); g[r0+r][c0+c]=y;});});},
    getResizedRange(a,b){return rng(g,r0,c0,nr+a,nc+b);}, getRow(i){return rng(g,r0+i,c0,1,nc);}, setNumberFormat(){}, setColumnHidden(){} }; }
  const wb={ getTable:n=>tables[n], getWorksheet:n=>sheets[n], addWorksheet:n=>{ const g=[]; const ws={g, getRange:a=>{ if(a==="A:A") return rng(g,0,0,1,1); return rng(g,0,0,1,1);},
    addTable:(r,h)=>{ const nc=r.getValues()[0].length; g[1]=Array(nc).fill(""); let n=1; const t={ getHeaderRowRange:()=>rng(g,0,0,1,nc), getRangeBetweenHeaderAndTotal:()=>rng(g,1,0,n,nc), getRowCount:()=>n,
      addRows:(i,v)=>{ v.forEach(x=>{g[1+n]=x.slice(); n++;}); }, getColumnByName:x=>({getRangeBetweenHeaderAndTotal:()=>rng(g,1,0,n,1)}), setName:x=>{tables[x]=t;} }; return t; } }; sheets[n]=ws; return ws; } };
  return {wb, sheets}; }
const code=fs.readFileSync("/tmp/hist-pa/hist.js","utf8"); const ctx={}; vm.createContext(ctx); vm.runInContext(code+";this.main=main;",ctx);
const {wb,sheets}=mkWb();
let r=ctx.main(wb,"-","-"); assert.strictEqual(r.pularClientes,0); assert.strictEqual(r.totalNaTabela,0); console.log("contagem vazia ok", r.mensagem);
const V=[{"Viagem":"100","Placa":"ABC1D23","Tipo_x0020_veículo":"TOCO","Transportadora":"Seara","Finalizada_x0020_em":"13/12/2026 15:00","Início real":"12/12/2026 08:00","__PowerAppsId__":"x"}];
const C=[{"Chave":"100|A","Viagem":"100","Seq":"1","Cliente":"A","Peso_x0020_líquido":"1277660,11","Chegada":"13/12/2026 10:00","Saída":"13/12/2026 14:30"},
         {"Chave":"100|B","Viagem":"100","Seq":"2","Cliente":"B","Peso líquido":"8,16","Chegada":"13/12/2026 14:40","Saída":"14/12/2026 15:10"},
         {"Chave":"200|X","Viagem":"200","Seq":"1","Cliente":"X"}];
r=ctx.main(wb,JSON.stringify(V),JSON.stringify(C)); console.log(r.mensagem); assert.strictEqual(r.novos,2); assert.strictEqual(r.semViagem,1);
const g=sheets["Historico"].g, cab=g[0]; const col=n=>cab.indexOf(n);
assert.strictEqual(g.length,3); assert.strictEqual(g[1][col("Peso líquido")],1277660.11); assert.strictEqual(g[1][col("Horas no cliente")],4.5); assert.strictEqual(g[2][col("Diárias")],1);
assert.strictEqual(g[1][col("Tipo veículo")],"TOCO"); assert.strictEqual(g[1][col("Chegada")],Date.UTC(2026,11,13,10)/864e5+25569);
r=ctx.main(wb,JSON.stringify({value:V}),JSON.stringify(C)); assert.strictEqual(r.novos,0); assert.strictEqual(r.atualizados,0); console.log("2ª vez:", r.mensagem);
V[0]["Finalizada_x0020_em"]="14/12/2026 09:00"; r=ctx.main(wb,JSON.stringify(V),JSON.stringify(C)); assert.strictEqual(r.atualizados,2); console.log("reaberta:", r.mensagem);
r=ctx.main(wb,"-","-"); assert.strictEqual(r.totalNaTabela,2); console.log("TODOS OK");
