/* Gera os arquivos do web app Google (google/dist) a partir do suplemento (app/).
   Uso: node google/build.js */
const fs = require("fs"), path = require("path");
const R = p => fs.readFileSync(path.join(__dirname, "..", p), "utf8");
const troca = (s, de, para, nome) => { if (!s.includes(de)) throw new Error("não achei: " + (nome || de.slice(0, 60))); return s.split(de).join(para); };
const dist = path.join(__dirname, "dist"); fs.mkdirSync(dist, {recursive: true});

/* ---- Backend.gs: mesma lógica, síncrona (no Apps Script tudo é síncrono) ---- */
let b = R("app/excel-backend.js");
b = troca(b, `async function hash(nome, pin){ const b = await crypto.subtle.digest("SHA-256", new TextEncoder().encode(N(nome) + "|" + String(pin).trim()));
    return [...new Uint8Array(b)].map(x => x.toString(16).padStart(2,"0")).join(""); }`,
  `function hash(nome, pin){ const b = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, N(nome) + "|" + String(pin).trim(), Utilities.Charset.UTF_8);
    return b.map(x => ((x + 256) % 256).toString(16).padStart(2,"0")).join(""); }`, "hash");
b = b.replace(/\bawait\s+/g, "").replace(/\basync\s+(?=function|\(|ctx|[a-zA-Z_]+\s*\()/g, "");
if (/\basync\b|\bawait\b/.test(b)) throw new Error("sobrou async/await: " + b.match(/.{40}\b(async|await)\b.{40}/)[0]);
b = b.replace(/new Date\(u\)\.getTimezoneOffset\(\)|d\.getTimezoneOffset\(\)/g, "180");
if (/getTimezoneOffset/.test(b)) throw new Error("sobrou getTimezoneOffset");
b = troca(b, `toLocaleString("pt-BR",{day:`, `toLocaleString("pt-BR",{timeZone:"America/Sao_Paulo",day:`, "f2");
b = "/* Gerado por google/build.js a partir de app/excel-backend.js — não edite aqui. */\n" + b;
fs.writeFileSync(path.join(dist, "Backend.gs"), b);
fs.writeFileSync(path.join(dist, "Codigo.gs"), R("google/src/Codigo.gs"));

/* ---- Index.html: a mesma tela, chamando o servidor do Apps Script ---- */
let h = R("app/taskpane.html");
h = troca(h, `<script src="https://appsforoffice.microsoft.com/lib/1/hosted/office.js"></script>\n`, "");
h = troca(h, `<script src="logica.js"></script>`, "<script>\n" + R("app/logica.js").replace(/<\/script/gi, "<\\/script") + "\n</script>");
h = troca(h, `<script src="excel-backend.js"></script>\n`, "");
h = troca(h, `function api(fn, ...a){ return (IS_LOCAL ? ExcelBackend : Demo)[fn](...a); }`,
  `const GAS = !!(window.google && google.script && google.script.run);
function api(fn, ...a){ if (!IS_LOCAL) return Demo[fn](...a);
  return new Promise((ok, ko) => google.script.run.withSuccessHandler(ok).withFailureHandler(e => ko(new Error((e && e.message || String(e)).replace(/^(Exception|Error):\\s*/, "")))).api(fn, a)); }`);
h = troca(h, `await ExcelBackend.setup(n, p) : {nome:n, h: IS_LOCAL ? await ExcelBackend.hash(n, p) : p}`, `await api("setup", n, p) : {nome:n, h: IS_LOCAL ? await api("hash", n, p) : p}`);
h = troca(h, `carregaJs("lib/xlsx.full.min.js").catch(() => carregaJs("https://cdnjs.cloudflare.com/ajax/libs/xlsx/0.18.5/xlsx.full.min.js"))`,
  `carregaJs("https://cdnjs.cloudflare.com/ajax/libs/xlsx/0.18.5/xlsx.full.min.js").catch(() => carregaJs("https://cdn.jsdelivr.net/npm/xlsx@0.18.5/dist/xlsx.full.min.js"))`);
h = troca(h, `carregaJs("lib/html2canvas.min.js")`, `carregaJs("https://cdnjs.cloudflare.com/ajax/libs/html2canvas/1.4.1/html2canvas.min.js").catch(() => carregaJs("https://cdn.jsdelivr.net/npm/html2canvas@1.4.1/dist/html2canvas.min.js"))`);
h = troca(h, "/* Dentro do Excel: grava nas tabelas da planilha (ExcelBackend). Fora do Excel: demonstração. */", "/* No Apps Script: grava na planilha Google pelo servidor. Fora dele: demonstração. */");
h = troca(h, `if (IS_LOCAL) { const ser = ExcelBackend._interno.ser;`, `if (false) { const ser = null;`);
h = troca(h, `if (window.Office && Office.onReady) Office.onReady(i => iniciar(i && i.host === Office.HostType.Excel)); else iniciar(false);`, `iniciar(GAS);`);
h = troca(h, "O Excel não deixou copiar direto", "O navegador não deixou copiar direto");
if (/ExcelBackend|Office\./.test(h)) throw new Error("sobrou referência ao Excel: " + h.match(/.{30}(ExcelBackend|Office\.).{30}/)[0]);
fs.writeFileSync(path.join(dist, "Index.html"), h);
console.log("ok:", fs.readdirSync(dist).map(f => f + " " + fs.statSync(path.join(dist, f)).size).join(", "));
