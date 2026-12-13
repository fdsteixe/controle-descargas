/* Teste do script "Historico Descargas" (Power Automate). Rode: npx tsc --strict --target es2019 --lib es2019 --outDir /tmp/hist-pa testes/excelscript-min.d.ts "power-automate/Historico Descargas.ts" && mv "/tmp/hist-pa/Historico Descargas.js" /tmp/hist-pa/hist.js && node testes/teste-historico-pa.js */
const fs=require("fs"),vm=require("vm"),assert=require("assert");
const nada=new Proxy(function(){},{get:(t,k)=>nada,apply:()=>nada});
function a1(a){ const m=a.match(/^([A-Z]+)(\d+)?(?::([A-Z]+)(\d+)?)?$/); const col=s=>[...s].reduce((x,c)=>x*26+c.charCodeAt(0)-64,0)-1;
  const c0=col(m[1]), r0=m[2]?Number(m[2])-1:0, c1=m[3]?col(m[3]):c0, r1=m[4]?Number(m[4])-1:(m[2]?r0:0); return [r0,c0,(m[2]||m[4]?r1-r0+1:1),c1-c0+1]; }
function mkWb(){ const sheets={}, tables={};
  function rng(g,r0,c0,nr,nc){ return {getValues(){const o=[];for(let r=0;r<nr;r++){const x=[];for(let c=0;c<nc;c++)x.push((g[r0+r]||[])[c0+c]??"");o.push(x);}return o;},
    setValues(v){ assert.strictEqual(v.length,nr); v.forEach((row,r)=>{assert.strictEqual(row.length,nc); g[r0+r]=g[r0+r]||[]; row.forEach((y,c)=>{assert(y!==undefined&&y!==null&&!(typeof y==="number"&&!isFinite(y)),"valor inválido "+y); g[r0+r][c0+c]=y;});});},
    clear(){ for(let r=r0;r<Math.min(g.length,r0+nr);r++) if(g[r]) for(let c=c0;c<c0+nc;c++) g[r][c]=""; },
    getResizedRange(a,b){return rng(g,r0,c0,nr+a,nc+b);}, getRow(i){return rng(g,r0+i,c0,1,nc);}, setNumberFormat(){}, setColumnHidden(){}, getFormat:()=>nada }; }
  const wb={ getTable:n=>tables[n], getWorksheet:n=>sheets[n], addWorksheet:n=>{ const g=[], charts=[]; const ws={g, charts,
    getRange:a=>{ const [r,c,nr,nc]=a1(a); return rng(g,r,c,nr,nc); }, getRangeByIndexes:(r,c,nr,nc)=>{ assert(nr>0&&nc>0); return rng(g,r,c,nr,nc); },
    getCharts:()=>charts.slice(), addChart:(t,r,s)=>{ assert(t&&s); const ch={t,src:r.getValues(),getTitle:()=>({setText:x=>{ch.titulo=x;}}),getLegend:()=>nada,setPosition:()=>{},delete:()=>charts.splice(charts.indexOf(ch),1)}; charts.push(ch); return ch; },
    setPosition(){}, setShowGridlines(){}, setTabColor(){},
    addTable:(r,h)=>{ const nc=r.getValues()[0].length; g[1]=Array(nc).fill(""); let n=1; const t={ getHeaderRowRange:()=>rng(g,0,0,1,nc), getRangeBetweenHeaderAndTotal:()=>rng(g,1,0,n,nc), getRowCount:()=>n,
      addRows:(i,v)=>{ v.forEach(x=>{g[1+n]=x.slice(); n++;}); }, getColumnByName:x=>({getRangeBetweenHeaderAndTotal:()=>rng(g,1,0,n,1)}), setName:x=>{tables[x]=t;} }; return t; } }; sheets[n]=ws; return ws; } };
  return {wb, sheets}; }
const code=fs.readFileSync("/tmp/hist-pa/hist.js","utf8");
const ctx={ExcelScript:{ChartType:{barClustered:"BarClustered",columnClustered:"ColumnClustered",lineMarkers:"LineMarkers"},ChartSeriesBy:{columns:"Columns"},ClearApplyTo:{all:"All"},HorizontalAlignment:{center:"Center"}}};
vm.createContext(ctx); vm.runInContext(code+";this.main=main;this.atualizarPainel=atualizarPainel;",ctx);
const {wb,sheets}=mkWb();
let r=ctx.main(wb,"-","-"); assert.strictEqual(r.pularClientes,0); assert.strictEqual(r.totalNaTabela,0); assert(!/NÃO/.test(r.mensagem),r.mensagem); console.log("contagem vazia ok:", r.mensagem);
const V=[{"Viagem":"100","Placa":"ABC1D23","Tipo_x0020_veículo":"TOCO","Transportadora":"Seara","Finalizada_x0020_em":"13/12/2026 15:00","Início real":"12/12/2026 08:00","__PowerAppsId__":"x"}];
const C=[{"Chave":"100|A","Viagem":"100","Seq":"1","Cliente":"A","Peso_x0020_líquido":"1277660,11","Chegada":"13/12/2026 10:00","Saída":"13/12/2026 14:30"},
         {"Chave":"100|B","Viagem":"100","Seq":"2","Cliente":"B","Peso líquido":"8,16","Chegada":"13/12/2026 14:40","Saída":"14/12/2026 15:10"},
         {"Chave":"200|X","Viagem":"200","Seq":"1","Cliente":"X"}];
r=ctx.main(wb,JSON.stringify(V),JSON.stringify(C)); console.log(r.mensagem); assert.strictEqual(r.novos,2); assert.strictEqual(r.semViagem,1); assert(!/NÃO/.test(r.mensagem));
const g=sheets["Historico"].g, cab=g[0]; const col=n=>cab.indexOf(n);
assert.strictEqual(g.length,3); assert.strictEqual(g[1][col("Peso líquido")],1277660.11); assert.strictEqual(g[1][col("Horas no cliente")],4.5); assert.strictEqual(g[2][col("Diárias")],1);
assert.strictEqual(g[1][col("Tipo veículo")],"TOCO"); assert.strictEqual(g[1][col("Chegada")],Date.UTC(2026,11,13,10)/864e5+25569);
r=ctx.main(wb,JSON.stringify({value:V}),JSON.stringify(C)); assert.strictEqual(r.novos,0); assert.strictEqual(r.atualizados,0); console.log("2ª vez:", r.mensagem);
V[0]["Finalizada_x0020_em"]="14/12/2026 09:00"; r=ctx.main(wb,JSON.stringify(V),JSON.stringify(C)); assert.strictEqual(r.atualizados,2); console.log("reaberta:", r.mensagem);
r=ctx.main(wb,"-","-"); assert.strictEqual(r.totalNaTabela,2); console.log("histórico ok");

/* ---- painel com massa simulada (60 dias, 6 clientes) ---- */
const {wb:wb2,sheets:sh2}=mkWb(); ctx.main(wb2,"-","-");
const dt=(d,h)=>{const x=new Date(Date.UTC(2026,11,13,h)-d*864e5); const z=n=>String(n).padStart(2,"0"); return `${z(x.getUTCDate())}/${z(x.getUTCMonth()+1)}/${x.getUTCFullYear()} ${z(x.getUTCHours())}:00`;};
const VV=[],CC=[]; const cli=["ATACADAO X","ASSAI Y","CARREFOUR Z","MERCADO W","PADARIA K","REDE L"], esp=[1,2,3,6,10,30];
for(let d=0;d<60;d++) for(let k=0;k<3;k++){ const id=String(1000+d*3+k), c=(d+k)%6; VV.push({Viagem:id,Placa:"PL"+k,"Tipo veículo":k?"TOCO":"TRUCK",Transportadora:"T"+k,"Finalizada em":dt(d,20)});
  CC.push({Chave:id+"|1",Viagem:id,Seq:"1",Cliente:cli[c],"Gerente":"GER "+(c%2),"Negócio":"NEG "+(c%3),"Peso líquido":"1000,5",Chegada:dt(d,6+k*3),Saída:dt(d-esp[c]/24,6+k*3)}); }
r=ctx.main(wb2,JSON.stringify(VV),JSON.stringify(CC)); console.log(r.mensagem); assert.strictEqual(r.novos,180); assert(/painel atualizado/.test(r.mensagem));
const P=sh2["Painel"], pg=P.g; const txt=pg.map(l=>(l||[]).join(" | ")).join("\n");

assert(/Clientes que mais demoram/.test(txt)); assert.strictEqual(P.charts.length,4);
const iK=pg.findIndex(l=>l&&l[1]==="Viagens finalizadas"); assert.strictEqual(pg[iK+1][1],90); assert.strictEqual(pg[iK+1][2],90); assert.strictEqual(pg[iK+2][2],90);
const iR=pg.findIndex(l=>l&&String(l[1]).startsWith("Clientes que mais demoram")); assert.strictEqual(pg[iR+2][1],"REDE L"); assert.strictEqual(pg[iR+2][2],30); assert.strictEqual(pg[iR+2][3],15);
console.log("gráficos:", P.charts.map(c=>c.titulo+" ("+c.src.length+")").join("; "));
// trocar parâmetros: período curto + meta 8h
P.g[2][2]=Date.UTC(2026,11,7)/864e5+25569; P.g[2][4]=Date.UTC(2026,11,13)/864e5+25569; P.g[2][6]=8;
r=ctx.main(wb2,"-","-"); assert(/painel atualizado/.test(r.mensagem), r.mensagem);
const iK2=P.g.findIndex(l=>l&&l[1]==="Viagens finalizadas"); assert.strictEqual(P.g[iK2+1][1],21); assert(/meta \(8h\)/.test(P.g[iK2][5]));
console.log("TODOS OK");
