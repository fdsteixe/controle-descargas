/* Teste da tela no navegador, com o Excel simulado. Uso: node testes/teste-tela.js <Controle_Descargas.xlsx> <pasta_prints> */
const {chromium} = require(process.env.PW || "playwright");
const fs = require("fs"), path = require("path"), http = require("http");
const raiz = path.join(__dirname, ".."), arq = process.argv[2], out = process.argv[3] || "/tmp/shots";
const srv = http.createServer((q, r) => { const f = path.join(raiz, decodeURIComponent(q.url.split("?")[0]));
  if (!fs.existsSync(f)) { r.statusCode = 404; return r.end(); } r.setHeader("Content-Type", f.endsWith(".html") ? "text/html; charset=utf-8" : "application/javascript"); r.end(fs.readFileSync(f)); });
(async () => {
  await new Promise(ok => srv.listen(8765, ok));
  const b = await chromium.launch({executablePath:"/usr/bin/google-chrome", args:["--no-sandbox"]});
  const pg = await b.newPage({viewport:{width:400, height:860}});
  const erros = []; pg.on("pageerror", e => erros.push(e.message)); pg.on("console", m => { if (m.type() === "error") erros.push(m.text()); });
  await pg.route(/fonts\.googleapis|fonts\.gstatic/, r => r.fulfill({status:200, body:""}));
  await pg.route(/appsforoffice/, r => r.fulfill({status:200, contentType:"application/javascript",
    body:`window.Office={HostType:{Excel:"Excel"},onReady:cb=>setTimeout(()=>cb({host:"Excel",platform:"OfficeOnline"}),50)};`}));
  const mock = fs.readFileSync(path.join(__dirname, "mock-excel.js"), "utf8");
  const XLSX = require("../app/lib/xlsx.full.min.js"), wb0 = XLSX.read(fs.readFileSync(arq), {cellDates:true}), ab = {};
  ["ESTRUTURA COMERCIAL","BASE ITENS","BASE VEÍCULOS"].forEach(n => ab[n] = XLSX.utils.sheet_to_json(wb0.Sheets[n], {header:1, raw:true, defval:""}));
  await pg.addInitScript(`(function(){ const module={exports:{}}; ${mock}; window.Excel = module.exports.criarExcel(${JSON.stringify(ab)}).Excel; })();`);
  await pg.goto("http://localhost:8765/app/taskpane.html");
  await pg.waitForSelector("#lNovo:not(.hide)"); await pg.screenshot({path:out + "/01-primeiro-acesso.png"});
  await pg.fill("#lNovo", "Felipe"); await pg.fill("#lPin", "1234"); await pg.click("#lOk");
  await pg.waitForSelector("#v-painel.on"); await pg.screenshot({path:out + "/02-painel-vazio.png"});
  // cadastros via tela: veículos
  await pg.click('#nav button[data-v="cadastros"]'); await pg.waitForSelector("#kTabs .tab");
  await pg.click('#kTabs [data-t="veic"]'); await pg.waitForSelector("#kBody .tag", {timeout:60000}); console.log("cadastro veículos:", await pg.textContent("#kTot"));
  await pg.screenshot({path:out + "/03-cadastros.png"});
  // importar base
  await pg.click('#nav button[data-v="importar"]'); await pg.setInputFiles("#impArq", arq);
  await pg.waitForSelector("#impOk", {timeout:60000}); await pg.screenshot({path:out + "/04-importar-previa.png", fullPage:true});
  // filtro de operadores: desmarca todos (botão desativa), marca 1, volta a marcar todos
  await pg.click("#impNenhum"); console.log("sem operador marcado, botão desativado:", await pg.$eval("#impOk", b => b.disabled));
  await pg.locator("#impOps input").first().check(); console.log("só 1 operador:", (await pg.textContent("#impOk")).trim(), "·", await pg.$$eval("#impOps input", x => x.length), "operadores na base");
  await pg.click("#impTodos"); console.log("todos:", (await pg.textContent("#impOk")).trim());
  await pg.click("#impOk"); await pg.waitForFunction(() => /concluída/.test(document.querySelector("#impRes").textContent), null, {timeout:120000});
  console.log("importação:", (await pg.textContent("#impRes")).replace(/\s+/g," ").slice(0, 300));
  await pg.screenshot({path:out + "/05-importar-fim.png", fullPage:true});
  // painel
  await pg.click('#nav button[data-v="painel"]'); await pg.waitForSelector("#pList .vc");
  console.log("cards no painel:", await pg.$$eval("#pList .vc", x => x.length));
  // chegada no 1º card com vários clientes
  const multi = await pg.$$eval("#pList .vc", xs => { const x = xs.find(e => /clientes/.test(e.querySelector(".vc-act").textContent)); return x && x.dataset.v; });
  await pg.click(`#pList .vc[data-v="${multi}"] [data-reg="chg"]`); await pg.waitForSelector("#mReg.open");
  await pg.screenshot({path:out + "/06-registrar-chegada.png"});
  await pg.evaluate(() => { const d = new Date(Date.now() - 27*36e5); document.querySelector("#rChg").value = new Date(d - d.getTimezoneOffset()*6e4).toISOString().slice(0,16); });
  await pg.click("#rOk"); await pg.waitForFunction(() => /Chegada registrada/.test(document.querySelector("#toast").textContent));
  await pg.waitForTimeout(400);
  await pg.click(`#pList .vc[data-v="${multi}"] .sm`); await pg.waitForTimeout(200);
  await pg.screenshot({path:out + "/07-painel-card-aberto.png"});
  // editar
  await pg.click(`#pList .vc[data-v="${multi}"] [data-ed]`); await pg.waitForSelector("#mEd.open"); await pg.screenshot({path:out + "/08-editar.png", fullPage:true});
  await pg.click('#eNeg [data-p="IN NATURA"]'); await pg.fill("#eGq", "BRUNO EYMARD"); await pg.waitForTimeout(100);
  await pg.click('#eGer [data-p="BRUNO EYMARD COIMBRA AZEVEDO"]'); await pg.fill("#eVd", "350,00"); await pg.click("#eOk");
  await pg.waitForFunction(() => /Viagem atualizada/.test(document.querySelector("#toast").textContent)); await pg.waitForTimeout(400);
  // filtros pendência
  await pg.click("#pPend"); await pg.waitForTimeout(200); await pg.screenshot({path:out + "/09-pendencias.png"});
  // resumo
  await pg.click('#nav button[data-v="resumo"]'); await pg.waitForTimeout(300); await pg.screenshot({path:out + "/10-resumo.png", fullPage:true});
  await pg.click("#rImg"); await pg.waitForSelector("#mImg.open", {timeout:30000}); await pg.waitForTimeout(300); await pg.screenshot({path:out + "/10b-imagem-modal.png"});
  const src = await pg.getAttribute("#iImg", "src"); fs.writeFileSync(out + "/10c-imagem-resumo.png", Buffer.from(src.split(",")[1], "base64")); await pg.click("#iNo");
  await pg.check("#rLemb"); console.log("lembrete:", await pg.textContent("#rLembP"));
  // lembrete dispara: simula último aviso há 4h
  await pg.evaluate(() => localStorage.setItem("dsc2.lembUlt", String(Date.now() - 4*36e5)));
  await pg.waitForSelector("#mImg.open", {timeout:40000}); console.log("lembrete abriu:", await pg.textContent("#iT")); await pg.click("#iNo");
  // filtro de monitor
  await pg.click('#nav button[data-v="painel"]'); const op = await pg.$$eval("#pMon option", o => o[1].value); await pg.selectOption("#pMon", op); await pg.waitForTimeout(200);
  console.log("monitor", op, "→ cards:", await pg.$$eval("#pList .vc", x => x.length), "·", await pg.textContent("#pLead"));
  await pg.screenshot({path:out + "/09b-filtro-monitor.png"}); await pg.selectOption("#pMon", "");
    // histórico / saída final
  await pg.click('#nav button[data-v="historico"]'); await pg.waitForTimeout(500); await pg.screenshot({path:out + "/11-historico.png", fullPage:true});
  // tela larga
  await pg.setViewportSize({width:1400, height:900}); await pg.click('#nav button[data-v="painel"]'); await pg.waitForTimeout(400);
  await pg.screenshot({path:out + "/12-painel-largo.png"});
  // imagem do painel para WhatsApp: mais uma chegada (5h atrás) para ter cores diferentes
  const outra = await pg.$$eval("#pBody tr.trip [data-reg=chg]", xs => xs.length ? xs[0].dataset.k : null);
  if (outra) { await pg.click(`#pBody [data-reg="chg"][data-k="${outra}"]`); await pg.waitForSelector("#mReg.open");
    await pg.evaluate(() => { const d = new Date(Date.now() - 5*36e5); document.querySelector("#rChg").value = new Date(d - d.getTimezoneOffset()*6e4).toISOString().slice(0,16); });
    await pg.click("#rOk"); await pg.waitForFunction(() => /Chegada registrada/.test(document.querySelector("#toast").textContent)); await pg.waitForTimeout(400); }
  await pg.click('#pFil [data-fil=""]'); await pg.waitForTimeout(200);
  await pg.click("#pTxt"); await pg.waitForTimeout(300); console.log("texto do painel:", await pg.textContent("#toast"));
  await pg.click("#pWa"); await pg.waitForSelector("#mImg.open", {timeout:30000}); console.log("imagem do painel:", await pg.textContent("#iT"));
  const srcP = await pg.getAttribute("#iImg", "src"); fs.writeFileSync(out + "/13-imagem-painel.png", Buffer.from(srcP.split(",")[1], "base64")); await pg.click("#iNo");
  console.log("erros no console:", erros.length ? erros : "nenhum");
  await b.close(); srv.close();
})().catch(e => { console.error("FALHOU", e); process.exit(1); });
