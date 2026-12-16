/* Simulador mínimo do Office.js (Excel) para testar o ExcelBackend no Node */
function erro(code, m){ const e = new Error(m); e.code = code; return e; }
function criarExcel(abasBase, tabelas){
  const wb = {tabs:{}, sheets:[]}; let ops = 0;
  const parse = a => { const m = /^([A-Z]+)(\d+):([A-Z]+)(\d+)$/.exec(a); const c = s => [...s].reduce((n,ch) => n*26 + ch.charCodeAt(0)-64, 0);
    return {c0:c(m[1])-1, r0:+m[2]-1, c1:c(m[3])-1, r1:+m[4]-1}; };
  class Rg {
    constructor(t, r, c, nr, nc){ this.t = t; this.r = r; this.c = c; this._nr = nr; this._nc = nc; this.format = {}; }
    get rowCount(){ return this._nr == null ? this.t.rows.length : this._nr; }
    get columnCount(){ return this._nc == null ? this.t.cols.length : this._nc; }
    load(){ return this; }
    get values(){ const out = []; for (let i = 0; i < this.rowCount; i++) { const row = this.t.rows[this.r + i]; if (!row) throw erro("InvalidArgument", "linha fora da tabela " + (this.r+i)); out.push(row.slice(this.c, this.c + this.columnCount)); } return out; }
    set values(v){ ops++; if (v.length !== this.rowCount || v.some(r => r.length !== this.columnCount)) throw erro("InvalidArgument", `dimensão errada ${v.length}x${v[0]&&v[0].length} ≠ ${this.rowCount}x${this.columnCount}`);
      v.forEach((r, i) => r.forEach((x, j) => { const row = this.t.rows[this.r + i]; if (!row) throw erro("InvalidArgument", "linha inexistente");
        if (this.c + j >= this.t.cols.length) throw erro("InvalidArgument", "coluna inexistente"); row[this.c + j] = typeof x === "string" && /^'/.test(x) ? x.slice(1) : x; })); }
    set numberFormat(v){ ops++; if (!Array.isArray(v) || v.length !== this.rowCount || v.some(r => r.length !== this.columnCount)) throw erro("InvalidArgument", "numberFormat dimensão errada"); }
    getCell(i, j){ if (i < 0 || j < 0) throw erro("InvalidArgument","getCell"); return new Rg(this.t, this.r + i, this.c + j, 1, 1); }
    getResizedRange(dr, dc){ const nr = this.rowCount + dr, nc = this.columnCount + dc; if (nr < 1 || nc < 1) throw erro("InvalidArgument","resize"); return new Rg(this.t, this.r, this.c, nr, nc); }
    getRow(i){ return new Rg(this.t, this.r + i, this.c, 1, this.columnCount); }
    delete(){ ops++; if (this.c !== 0 || this.columnCount !== this.t.cols.length) throw erro("InvalidArgument","delete parcial"); this.t.rows.splice(this.r, this.rowCount); if (!this.t.rows.length) throw erro("InvalidOperation","tabela sem linhas"); }
    clear(){ ops++; for (let i = 0; i < this.rowCount; i++) for (let j = 0; j < this.columnCount; j++) this.t.rows[this.r+i][this.c+j] = ""; }
  }
  function novaTabela(nome, cols){ const t = {name:nome, cols, rows:[cols.map(() => "")], style:""};
    t.api = {
      get name(){ return t.name; }, set name(n){ delete wb.tabs[t.name]; t.name = n; wb.tabs[n] = t; }, set style(s){ t.style = s; },
      getDataBodyRange: () => new Rg(t, 0, 0, null, null),
      getHeaderRowRange: () => ({ load(){ return this; }, get values(){ return [t.cols.slice()]; } }),
      columns:{ add(_, __, nome){ ops++; t.cols.push(nome || "Coluna" + (t.cols.length + 1)); t.rows.forEach(r => r.push("")); },
        getItem: n => { const j = t.cols.indexOf(n); if (j < 0) throw erro("ItemNotFound","coluna " + n); return {getDataBodyRange: () => new Rg(t, 0, j, null, 1)}; }},
      rows:{ add(_, vals){ ops++; vals.forEach(r => { if (r.length !== t.cols.length) throw erro("InvalidArgument","rows.add largura"); t.rows.push(r.map(x => typeof x === "string" && /^'/.test(x) ? x.slice(1) : x)); }); },
        getItemAt: i => ({ delete(){ ops++; if (!t.rows[i]) throw erro("InvalidArgument","getItemAt " + i); if (t.rows.length === 1) throw erro("InvalidOperation","apagar última linha"); t.rows.splice(i, 1); },
          getRange: () => new Rg(t, i, 0, 1, null) }) }
    };
    wb.tabs[nome] = t; return t; }
  function folha(nome){ const ws = {name:nome, cells:{}};
    ws.api = { name:nome, getRange: a => ({ set values(v){ ws.cells[a] = v; }, set numberFormat(v){}, format:{} }),
      activate(){}, tables:{ add(a){ const p = parse(a); const hdrKey = Object.keys(ws.cells).find(k => parse(k).r0 === 0) ; const cols = (ws.cells[hdrKey] || [[]])[0];
        const t = novaTabela("Tabela" + (Object.keys(wb.tabs).length + 1), cols.slice(0, p.c1 - p.c0 + 1)); return t.api; } } };
    wb.sheets.push(ws); return ws.api; }
  const workbook = {
    tables:{ load(){}, get items(){ return Object.values(wb.tabs).map(t => ({name:t.name})); },
      getItem(n){ const t = wb.tabs[n]; if (!t) throw erro("ItemNotFound", "Tabela " + n + " não existe"); return t.api; } },
    worksheets:{ load(){}, get items(){ return wb.sheets.map(s => ({name:s.name})); }, add: n => folha(n),
      getItemOrNullObject: n => { const g = (abasBase || {})[n]; if (!g) return {isNullObject:true};
        const w = Math.max(...g.map(r => r.length)), t = {rows:g.map(r => Array.from({length:w}, (_, j) => r[j] ?? "")), cols:Array(w).fill("")};
        return {isNullObject:false, getUsedRange: () => new Rg(t, 0, 0, t.rows.length, w)}; } }
  };
  const Excel = { run: async fn => fn({workbook, sync: async () => {}}) };
  for (const n in (abasBase || {})) wb.sheets.push({name:n, cells:{}});
  for (const [n, aba, cols, rows] of (tabelas || [])) { const t = novaTabela(n, cols); if (rows.length) t.rows = rows.map(r => cols.map((_, j) => r[j] ?? "")); wb.sheets.push({name:aba, cells:{}}); }
  return {Excel, wb, ops: () => ops};
}
module.exports = {criarExcel};
