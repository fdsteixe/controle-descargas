/* Resumo: veículo com 2 negócios / 2 gerentes no mesmo cliente conta para cada um */
const assert = require("assert"), {Logica} = require("../app/logica.js");
const gerNeg = {"MAX ARAUJO DE SOUZA":"ALIM. PREP.", "BRUNO EYMARD COIMBRA AZEVEDO":"IN NATURA"};
const c = {cli:"ATACADAO", neg:"ALIM. PREP.", ger:"MAX ARAUJO DE SOUZA"};
// sem edição: 1 par
assert.deepStrictEqual(Logica.paresResumo({negs:["ALIM. PREP."], gers:["MAX ARAUJO DE SOUZA"], cls:[c]}, c, gerNeg), [{neg:"ALIM. PREP.", ger:"MAX ARAUJO DE SOUZA"}]);
// editada com 2 negócios e 2 gerentes: 2 pares, cada gerente com o seu negócio
const v = {negs:["ALIM. PREP.","IN NATURA"], gers:["MAX ARAUJO DE SOUZA","BRUNO EYMARD COIMBRA AZEVEDO"], cls:[c]};
const p = Logica.paresResumo(v, c, gerNeg);
assert.deepStrictEqual(p, [{neg:"ALIM. PREP.", ger:"MAX ARAUJO DE SOUZA"}, {neg:"IN NATURA", ger:"BRUNO EYMARD COIMBRA AZEVEDO"}]);
// 2 negócios e 1 gerente: 2 pares com o mesmo gerente
assert.strictEqual(Logica.paresResumo({negs:["ALIM. PREP.","IN NATURA"], gers:["MAX ARAUJO DE SOUZA"], cls:[c]}, c, gerNeg).length, 2);
// gerente de OUTRO cliente da viagem não conta no cliente onde o veículo está parado
const c2 = {cli:"OUTRO", neg:"ALIM. PREP.", ger:"CESAR"};
const v3 = {negs:["ALIM. PREP.","IN NATURA"], gers:["MAX ARAUJO DE SOUZA","CESAR","BRUNO EYMARD COIMBRA AZEVEDO"], cls:[c, c2]};
assert.deepStrictEqual(Logica.paresResumo(v3, c, gerNeg), [{neg:"ALIM. PREP.", ger:"MAX ARAUJO DE SOUZA"}, {neg:"IN NATURA", ger:"BRUNO EYMARD COIMBRA AZEVEDO"}]);
// diretor: Nelson 1 e Luiz Cláudio 1; Total Geral distinto = 1
const dirNeg = {"ALIM. PREP.":"Nelson", "IN NATURA":"Luiz Claudio"};
const porDir = {}; p.forEach(x => { const d = dirNeg[x.neg]; porDir[d] = (porDir[d] || new Set()).add("v1"); });
assert.strictEqual(porDir.Nelson.size, 1); assert.strictEqual(porDir["Luiz Claudio"].size, 1);
console.log("✔ resumo: 1 veículo com 2 negócios/2 gerentes →", JSON.stringify(p), "→ Nelson 1, Luiz Cláudio 1, total geral 1");
