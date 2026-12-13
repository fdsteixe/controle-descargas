/* =====================================================================
   Controle de Descargas — web app (Google Apps Script)
   A planilha Google é o banco de dados. A lógica (Backend.gs) é a mesma do
   suplemento do Excel; este arquivo traduz as chamadas do Excel para o
   Planilhas Google (SpreadsheetApp).
   ===================================================================== */
const TZ = "America/Sao_Paulo";

function doGet() {
  return HtmlService.createHtmlOutputFromFile("Index")
    .setTitle("Controle de Descargas")
    .addMetaTag("viewport", "width=device-width, initial-scale=1")
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/** funções que a tela pode chamar (as demais ficam só no servidor) */
const PERMITIDAS = ["getEquipe", "setup", "hash", "getData", "importarBase", "editarViagem", "registrar", "getHistorico", "desarquivar",
  "getExport", "listCad", "saveCad", "delCad", "importCad", "saveConfig"];
const MAX_ERROS = 5, BLOQUEIO_S = 15 * 60;   // 5 PINs errados → nome bloqueado por 15 minutos

/** chamada única da tela: api("getData", [cred]) */
function api(fn, args) {
  if (PERMITIDAS.indexOf(fn) < 0) throw new Error("Função não permitida: " + fn);
  args = args || [];
  const cred = args[0], nome = cred && typeof cred === "object" ? String(cred.nome || "").trim().toUpperCase() : "";
  const cache = CacheService.getScriptCache(), chave = "erros:" + nome;
  if (nome && Number(cache.get(chave) || 0) >= MAX_ERROS) throw new Error("PIN inválido. Muitas tentativas erradas: aguarde 15 minutos.");
  const leitura = /^(getEquipe|getData|getHistorico|getExport|listCad|hash)$/.test(fn);
  const lock = LockService.getScriptLock();
  if (!leitura) lock.waitLock(30000);
  try {
    const r = ExcelBackend[fn].apply(null, args);
    if (nome) cache.remove(chave);
    if (fn === "importarBase") limparUmaVezPorDia();
    return r === undefined ? null : JSON.parse(JSON.stringify(r));
  } catch (e) {
    if (nome && /PIN/.test(e && e.message)) cache.put(chave, String(Number(cache.get(chave) || 0) + 1), BLOQUEIO_S);
    throw e;
  } finally { if (!leitura) lock.releaseLock(); }
}

/* ============ limpeza do histórico já copiado para o Excel ============
   O fluxo do Power Automate copia o histórico para o Excel Online de hora em hora e, a cada
   cópia bem-sucedida, acrescenta uma linha na aba Copia_Excel. Aqui apagamos do Google as
   viagens finalizadas há mais de DIAS_HIST dias E que já existiam numa cópia confirmada.
   Roda junto com a importação da base Ravex (no máximo 1 vez por dia). */
const DIAS_HIST = 30, ABA_LOG = "Copia_Excel";

function limparUmaVezPorDia() {
  const cache = CacheService.getScriptCache();
  if (cache.get("limpeza")) return;
  try { const r = limparHistorico(); cache.put("limpeza", "1", 20 * 3600); console.log("Limpeza do histórico: " + JSON.stringify(r)); }
  catch (e) { console.error("Limpeza do histórico falhou: " + (e && e.stack || e)); }
}

/** data/hora de uma célula (Date ou texto "dd/mm/aaaa hh:mm") → ms */
function msDe(v) {
  if (Object.prototype.toString.call(v) === "[object Date]") return v.getTime();
  const m = /^(\d{1,2})\/(\d{1,2})\/(\d{4})(?:\s+(\d{1,2}):(\d{2}))?/.exec(String(v || "").trim());
  return m ? Date.UTC(+m[3], +m[2] - 1, +m[1], +(m[4] || 0) + 3, +(m[5] || 0)) : null;   // Brasília = UTC-3
}

/** apaga as linhas antigas; agora = ms (para testes). Devolve o que fez. */
function limparHistorico(agora) {
  const ss = SpreadsheetApp.getActive(), log = ss.getSheetByName(ABA_LOG);
  if (!log || log.getLastRow() < 2) return { apagadas: 0, motivo: "sem cópia confirmada para o Excel ainda" };
  const datas = log.getRange(2, 1, log.getLastRow() - 1, 1).getValues().map(l => msDe(l[0])).filter(x => x);
  if (!datas.length) return { apagadas: 0, motivo: "sem cópia confirmada para o Excel ainda" };
  const ultimaCopia = Math.max.apply(null, datas);
  agora = agora || Date.now();
  // só o que terminou há mais de 30 dias E pelo menos 1 dia antes da última cópia confirmada
  const limite = Math.min(agora - DIAS_HIST * 864e5, ultimaCopia - 864e5);
  const hv = ss.getSheetByName("Hist_Viagens"), hc = ss.getSheetByName("Hist_Clientes");
  const velhas = {};
  const nv = filtrar(hv, "Finalizada em", (l, i) => { const t = msDe(l[i.fim]); if (t && t < limite) { velhas[String(l[i.v]).trim()] = 1; return false; } return true; });
  const nc = filtrar(hc, null, (l, i) => !velhas[String(l[i.v]).trim()]);
  // a aba de log não precisa crescer para sempre
  if (log.getLastRow() > 201) log.deleteRows(2, log.getLastRow() - 201);
  return { apagadasViagens: nv, apagadasClientes: nc, limite: new Date(limite).toISOString() };
}

/** mantém só as linhas em que manter() = true; reescreve a aba de uma vez (rápido). Devolve quantas saíram. */
function filtrar(sh, colFim, manter) {
  if (!sh || sh.getLastRow() < 2) return 0;
  const w = sh.getLastColumn(), cab = sh.getRange(1, 1, 1, w).getValues()[0].map(String);
  const i = { v: cab.indexOf("Viagem"), fim: colFim ? cab.indexOf(colFim) : -1 };
  if (i.v < 0 || (colFim && i.fim < 0)) throw new Error("Colunas não encontradas em " + sh.getName());
  const n = sh.getLastRow() - 1, rg = sh.getRange(2, 1, n, w), linhas = rg.getValues();
  const ficam = linhas.filter(l => l.join("") === "" || manter(l, i)).filter(l => l.join("") !== "");
  const saem = linhas.filter(l => l.join("") !== "").length - ficam.length;
  if (!saem) return 0;
  rg.clearContent();
  if (ficam.length) sh.getRange(2, 1, ficam.length, w).setValues(ficam);
  const sobra = n - Math.max(1, ficam.length);          // deixa ao menos 1 linha (tabela vazia = 1 linha vazia)
  if (sobra > 0) sh.deleteRows(2 + Math.max(1, ficam.length), sobra);
  return saem;
}

/** rode uma vez pelo editor para autorizar e ajustar o fuso da planilha */
function instalar() {
  const ss = SpreadsheetApp.getActive();
  ss.setSpreadsheetTimeZone(TZ);
  Logger.log("Planilha pronta. Fuso: " + ss.getSpreadsheetTimeZone() + ". Abas: " + ss.getSheets().map(s => s.getName()).join(", "));
}

/* ======================= tradutor Excel → Planilhas Google ======================= */
const Excel = (() => {
  const SER0 = 25569, OFF = 3 * 3600e3;               // Brasília UTC-3 (sem horário de verão)
  const serDe = d => (d.getTime() - OFF) / 864e5 + SER0;
  const conv = v => v instanceof Date ? serDe(v) : v;
  const fmtG = f => String(f || "");
  const erro = (code, m) => { const e = new Error(m); e.code = code; return e; };
  const colN = s => s.split("").reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0);
  const a1 = a => { const m = /^([A-Z]+)(\d+)(?::([A-Z]+)(\d+))?$/.exec(a); if (!m) throw erro("InvalidArgument", "endereço " + a);
    const r0 = +m[2], c0 = colN(m[1]); return m[3] ? {r: r0, c: c0, nr: +m[4] - r0 + 1, nc: colN(m[3]) - c0 + 1} : {r: r0, c: c0, nr: 1, nc: 1}; };

  /** intervalo: linha/coluna 1-based na aba; nr/nc podem ser funções (tamanho atual da tabela) */
  function Rg(sh, r, c, nr, nc) {
    const NR = () => typeof nr === "function" ? nr() : nr, NC = () => typeof nc === "function" ? nc() : nc;
    const g = () => sh.getRange(r, c, NR(), NC());
    let lidos = null;                                    // como no Excel: lê uma vez a cada load()
    const o = {
      load() { lidos = null; return o; },
      get rowCount() { return NR(); }, get columnCount() { return NC(); },
      get values() { return lidos || (lidos = g().getValues().map(l => l.map(conv))); },
      set values(v) { lidos = null;
        if (v.length !== NR() || v.some(l => l.length !== NC())) throw erro("InvalidArgument", `dimensão ${v.length}x${v[0] && v[0].length} ≠ ${NR()}x${NC()}`);
        g().setValues(v.map(l => l.map(x => x == null ? "" : x)));
      },
      set numberFormat(f) { g().setNumberFormats(f.map(l => l.map(fmtG))); },
      format: { set columnWidth(w) { sh.setColumnWidths(c, NC(), Math.round(w * 1.33)); } },
      getCell(i, j) { if (i < 0 || j < 0) throw erro("InvalidArgument", "getCell"); return Rg(sh, r + i, c + j, 1, 1); },
      getResizedRange(dr, dc) { const a = NR() + dr, b = NC() + dc; if (a < 1 || b < 1) throw erro("InvalidArgument", "resize"); return Rg(sh, r, c, a, b); },
      getRow(i) { return Rg(sh, r + i, c, 1, NC()); },
      clear() { g().clearContent(); },
      delete() { sh.deleteRows(r, NR()); }
    };
    return o;
  }

  function Tabela(sh, nome) {
    const nc = () => Math.max(1, sh.getLastColumn());
    const corpo = () => Math.max(1, sh.getLastRow() - 1);   // tabela vazia = 1 linha vazia (como no Excel)
    const cab = () => sh.getRange(1, 1, 1, nc()).getValues()[0].map(String);
    return {
      name: nome, set style(s) {},
      getDataBodyRange: () => Rg(sh, 2, 1, corpo, nc),
      columns: { getItem: n => { const j = cab().indexOf(n); if (j < 0) throw erro("ItemNotFound", "coluna " + n); return { getDataBodyRange: () => Rg(sh, 2, j + 1, corpo, 1) }; } },
      rows: {
        add(_, vals) { if (!vals.length) return; const n = corpo(), w = nc();
          if (vals.some(l => l.length !== w)) throw erro("InvalidArgument", "rows.add largura");
          sh.getRange(2 + n, 1, vals.length, w).setValues(vals.map(l => l.map(x => x == null ? "" : x))); },
        getItemAt: i => ({ delete() { if (corpo() === 1) throw erro("InvalidOperation", "apagar última linha"); sh.deleteRow(2 + i); }, getRange: () => Rg(sh, 2 + i, 1, 1, nc) })
      }
    };
  }

  const nomeDaAba = () => { const m = {}; Object.keys(ExcelBackend.SCH).forEach(t => m[t] = ExcelBackend.SCH[t].aba); return m; };

  function contexto() {
    const ss = SpreadsheetApp.getActive(), mapa = nomeDaAba();
    const aba = n => ss.getSheetByName(n);
    const tabelaDe = n => { const sh = aba(mapa[n] || n); if (!sh || sh.getLastRow() < 1) throw erro("ItemNotFound", "Tabela " + n + " não existe"); return Tabela(sh, n); };
    const folha = sh => ({
      name: sh.getName(),
      getRange: a => { const p = a1(a); return Rg(sh, p.r, p.c, p.nr, p.nc); },
      tables: { add(a) { const p = a1(a); sh.getRange(p.r, p.c, 1, p.nc).setFontWeight("bold").setBackground("#1B2952").setFontColor("#FFFFFF"); sh.setFrozenRows(1);
        return Tabela(sh, sh.getName()); } },
      activate() {}
    });
    const workbook = {
      tables: {
        load() {}, get items() { return Object.keys(mapa).filter(t => { const sh = aba(mapa[t]); return sh && sh.getLastRow() >= 1; }).map(t => ({ name: t })); },
        getItem: n => tabelaDe(n)
      },
      worksheets: {
        load() {}, get items() { return ss.getSheets().map(s => ({ name: s.getName() })); },
        add: n => folha(ss.insertSheet(n)),
        getItemOrNullObject: n => { const sh = aba(n); if (!sh) return { isNullObject: true };
          return { isNullObject: false, getUsedRange: () => Rg(sh, 1, 1, Math.max(1, sh.getLastRow()), Math.max(1, sh.getLastColumn())) }; }
      }
    };
    return { workbook, sync() {} };
  }
  return { run: fn => fn(contexto()) };
})();
