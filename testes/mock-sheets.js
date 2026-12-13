/* Simulador mínimo do SpreadsheetApp (Planilhas Google) para testar o web app no Node */
function criarSheets(){
  const abas = []; let ops = 0;
  const vazio = v => v === "" || v == null;
  function Aba(nome){ const g = []; // g[r][c], 0-based
    let cache = null; const sujo = () => { cache = null; };
    const medir = () => { if (cache) return cache; let R = 0, C = 0; g.forEach((l, r) => l && l.forEach((v, c) => { if (!vazio(v)) { R = Math.max(R, r + 1); C = Math.max(C, c + 1); } })); return cache = {R, C}; };
    const lastRow0 = () => { for (let r = g.length - 1; r >= 0; r--) if (g[r] && g[r].some(v => !vazio(v))) return r + 1; return 0; };
    const lastCol0 = () => { let m = 0; g.forEach(l => l && l.forEach((v, c) => { if (!vazio(v)) m = Math.max(m, c + 1); })); return m; };
    const lastRow = () => medir().R, lastCol = () => medir().C;
    const put = (r, c, v) => { cache = null; while (g.length <= r) g.push([]); while (g[r].length <= c) g[r].push(""); g[r][c] = v; };
    const conv = v => { if (typeof v === "string" && /^'/.test(v)) return v.slice(1); if (typeof v === "string" && /^\d{1,15}$/.test(v)) return Number(v); return v; };
    const sh = { g, getName: () => nome, getLastRow: lastRow, getLastColumn: lastCol, setFrozenRows(){}, setColumnWidths(){},
      getRange(r, c, nr, nc){ if (typeof r === "string") throw new Error("A1 não suportado no simulador"); nr = nr || 1; nc = nc || 1;
        if (r < 1 || c < 1 || nr < 1 || nc < 1) throw new Error(`getRange inválido ${r},${c},${nr},${nc}`);
        return { getValues(){ ops++; const o = []; for (let i = 0; i < nr; i++){ const l = []; for (let j = 0; j < nc; j++){ const x = (g[r-1+i] || [])[c-1+j]; l.push(x == null ? "" : x); } o.push(l); } return o; },
          setValues(v){ ops++; if (v.length !== nr || v.some(l => l.length !== nc)) throw new Error("setValues dimensão"); v.forEach((l, i) => l.forEach((x, j) => { if (x === undefined) throw new Error("undefined"); put(r-1+i, c-1+j, conv(x)); })); return this; },
          setNumberFormats(f){ ops++; if (f.length !== nr) throw new Error("formats dimensão"); return this; }, setNumberFormat(){ return this; },
          clearContent(){ ops++; for (let i = 0; i < nr; i++) for (let j = 0; j < nc; j++) if (g[r-1+i]) put(r-1+i, c-1+j, ""); return this; },
          setFontWeight(){ return this; }, setBackground(){ return this; }, setFontColor(){ return this; } }; },
      deleteRow(r){ ops++; sujo(); g.splice(r - 1, 1); }, deleteRows(r, n){ ops++; sujo(); g.splice(r - 1, n); } };
    return sh; }
  const ss = { getSheetByName: n => abas.find(a => a.getName() === n) || null, getSheets: () => abas.slice(),
    insertSheet(n){ if (abas.some(a => a.getName() === n)) throw new Error("aba já existe " + n); const a = Aba(n); abas.push(a); return a; },
    setSpreadsheetTimeZone(){}, getSpreadsheetTimeZone: () => "America/Sao_Paulo" };
  const crypto = require("crypto");
  const globais = {
    SpreadsheetApp: { getActive: () => ss },
    LockService: { getScriptLock: () => ({ waitLock(){}, releaseLock(){} }) },
    Utilities: { DigestAlgorithm: {SHA_256: "sha256"}, Charset: {UTF_8: "utf8"},
      computeDigest: (alg, s) => Array.from(crypto.createHash("sha256").update(s, "utf8").digest()).map(b => b > 127 ? b - 256 : b) },
    HtmlService: {}, Logger: { log(){} },
    CacheService: { getScriptCache: () => { const m = (globalThis.__cache = globalThis.__cache || {}); return { get: k => m[k] ?? null, put: (k, v) => { m[k] = v; }, remove: k => { delete m[k]; } }; } }
  };
  return { ss, globais, ops: () => ops, abas };
}
/** carrega Backend.gs + Codigo.gs num contexto com o simulador; abasBase = {nome: [[...]]} */
function carregarGas(dist, abasBase){
  const fs = require("fs"), vm = require("vm"), M = criarSheets();
  for (const n in (abasBase || {})) { const a = M.ss.insertSheet(n); abasBase[n].forEach((l, i) => l.forEach((v, j) => { if (v !== "" && v != null) a.g[i] = a.g[i] || [], a.g[i][j] = v instanceof Date ? (v.getTime() - 3*3600e3)/864e5 + 25569 : v; })); }
  const ctx = Object.assign({ console }, M.globais); vm.createContext(ctx);
  const code = fs.readFileSync(dist + "/Backend.gs", "utf8") + "\n" + fs.readFileSync(dist + "/Codigo.gs", "utf8") + "\n;this.ExcelBackend = ExcelBackend; this.api = api; this.PERMITIDAS = PERMITIDAS;";
  vm.runInContext(code, ctx);
  /* B com a mesma interface do ExcelBackend, mas passando pelo api() do servidor (JSON, trava) */
  const B = new Proxy({}, { get: (_, fn) => fn === "SCH" ? ctx.ExcelBackend.SCH : (...a) => Promise.resolve().then(() => { const o0 = M.ops(); const r = ctx.PERMITIDAS.includes(fn) ? ctx.api(fn, JSON.parse(JSON.stringify(a))) : ctx.ExcelBackend[fn](...a); if (process.env.OPS) console.log("   [ops]", fn, M.ops() - o0); return r == null ? r : JSON.parse(JSON.stringify(r)); }) });
  return { B, M, ctx };
}
module.exports = { criarSheets, carregarGas };
