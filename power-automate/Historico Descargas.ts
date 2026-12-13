/* Controle de Descargas — Histórico vindo do Google.
   Script do Excel Online (Automatizar → Novo script). Usado pelo fluxo do Power Automate.
   1ª chamada (viagensJson e clientesJson = "-"): devolve quantas linhas o fluxo pode pular no Google.
   2ª chamada (com as linhas do Google): grava só as viagens/clientes que ainda não estão na tabela.
   A tabela "HistDescargas" (aba "Histórico") é criada sozinha na primeira vez. */

interface Linha { [campo: string]: string | number | boolean | null; }
interface Resultado {
  pularViagens: number;
  pularClientes: number;
  novos: number;
  atualizados: number;
  semViagem: number;
  totalNaTabela: number;
  mensagem: string;
}

const ABA = "Historico";
const TABELA = "HistDescargas";
const COLS = ["Chave", "Viagem", "Placa", "Tipo veículo", "Transportadora", "Operador", "Negócios", "Gerentes", "Status",
  "NF primeira", "NF última", "Início real", "Finalizada em", "Seq cliente", "Cliente", "Negócio (cliente)", "Gerente (cliente)",
  "Supervisor", "Item principal", "Qtd NFs", "Peso líquido", "Chegada", "Saída", "Horas no cliente", "Diárias",
  "Chegada por", "Saída por", "Obs", "Copiado em"];
const DATAS = ["Início real", "Finalizada em", "Chegada", "Saída", "Copiado em"];
const MARGEM = 300; // linhas relidas do Google por segurança (viagens reabertas e finalizadas de novo)

function main(workbook: ExcelScript.Workbook, viagensJson: string, clientesJson: string): Resultado {
  // na 1ª chamada do fluxo os dois vêm como "-" (só contar)
  if (viagensJson === "-") viagensJson = "";
  if (clientesJson === "-") clientesJson = "";
  const tabela = garantirTabela(workbook);
  const cab = tabela.getHeaderRowRange().getValues()[0].map(x => String(x));
  const iCol = (nome: string) => cab.indexOf(nome);
  const nLin = tabela.getRowCount();
  const corpo = nLin > 0 ? tabela.getRangeBetweenHeaderAndTotal().getValues() : [];
  const iChave = iCol("Chave"), iViagem = iCol("Viagem"), iFim = iCol("Finalizada em");
  if (iChave < 0 || iViagem < 0) throw new Error("A tabela " + TABELA + " precisa das colunas Chave e Viagem.");

  const linhaDe = new Map<string, number>();
  const vazias: number[] = [];
  const viagensNaTabela = new Set<string>();
  corpo.forEach((r, i) => {
    const k = String(r[iChave]).trim();
    if (!k) { vazias.push(i); return; }
    linhaDe.set(k, i);
    viagensNaTabela.add(String(r[iViagem]).trim());
  });

  const res: Resultado = {
    pularViagens: Math.max(0, viagensNaTabela.size - MARGEM),
    pularClientes: Math.max(0, linhaDe.size - MARGEM),
    novos: 0, atualizados: 0, semViagem: 0, totalNaTabela: linhaDe.size, mensagem: ""
  };
  if (!viagensJson && !clientesJson) { res.mensagem = "Contagem feita"; return res; }

  const viagens = lerJson(viagensJson), clientes = lerJson(clientesJson);
  const mV = new Map<string, Linha>();
  viagens.forEach(v => { const id = txt(campo(v, "Viagem")); if (id) mV.set(id, v); });

  const agora = Date.now() / 864e5 + 25569 - 3 / 24; // horário de Brasília
  const novas: (string | number)[][] = [];
  clientes.forEach(c => {
    const k = txt(campo(c, "Chave")); if (!k) return;
    const vid = txt(campo(c, "Viagem")), v = mV.get(vid);
    if (!v) { res.semViagem++; return; } // a viagem chega na próxima rodada
    const chg = data(campo(c, "Chegada")), sai = data(campo(c, "Saída"));
    const horas = typeof chg === "number" && typeof sai === "number" ? Math.round((sai - chg) * 24 * 100) / 100 : "";
    const val: { [nome: string]: string | number } = {
      "Chave": k, "Viagem": vid, "Placa": txt(campo(v, "Placa")), "Tipo veículo": txt(campo(v, "Tipo veículo")),
      "Transportadora": txt(campo(v, "Transportadora")), "Operador": txt(campo(v, "Operador")),
      "Negócios": txt(campo(v, "Negócios")), "Gerentes": txt(campo(v, "Gerentes")), "Status": txt(campo(v, "Status")),
      "NF primeira": txt(campo(v, "NF primeira")), "NF última": txt(campo(v, "NF última")),
      "Início real": data(campo(v, "Início real")), "Finalizada em": data(campo(v, "Finalizada em")),
      "Seq cliente": num(campo(c, "Seq")), "Cliente": txt(campo(c, "Cliente")), "Negócio (cliente)": txt(campo(c, "Negócio")),
      "Gerente (cliente)": txt(campo(c, "Gerente")), "Supervisor": txt(campo(c, "Supervisor")),
      "Item principal": txt(campo(c, "Item principal")), "Qtd NFs": num(campo(c, "Qtd NFs")), "Peso líquido": num(campo(c, "Peso líquido")),
      "Chegada": chg, "Saída": sai, "Horas no cliente": horas, "Diárias": typeof horas === "number" ? Math.floor(horas / 24) : "",
      "Chegada por": txt(campo(c, "Chegada por")), "Saída por": txt(campo(c, "Saída por")), "Obs": txt(campo(c, "Obs")), "Copiado em": agora
    };
    const linha = cab.map(n => n in val ? val[n] : "");
    const i = linhaDe.get(k);
    if (i === undefined) { novas.push(linha); linhaDe.set(k, -1); return; }
    if (i < 0) return; // repetida no próprio lote
    // já existe: só regrava se a viagem foi reaberta e finalizada de novo
    if (iFim >= 0 && mudou(corpo[i][iFim], val["Finalizada em"])) {
      tabela.getRangeBetweenHeaderAndTotal().getRow(i).setValues([linha]);
      res.atualizados++;
    }
  });

  // usa primeiro as linhas vazias da tabela (a tabela nova nasce com uma), depois acrescenta
  let p = 0;
  while (p < novas.length && p < vazias.length) { tabela.getRangeBetweenHeaderAndTotal().getRow(vazias[p]).setValues([novas[p]]); p++; }
  if (p < novas.length) tabela.addRows(-1, novas.slice(p));
  res.novos = novas.length;
  if (novas.length || res.atualizados) formatar(tabela);
  res.totalNaTabela = linhaDe.size;
  res.mensagem = `${res.novos} linha(s) nova(s), ${res.atualizados} atualizada(s)` + (res.semViagem ? `, ${res.semViagem} esperando a viagem` : "");
  return res;
}

function garantirTabela(wb: ExcelScript.Workbook): ExcelScript.Table {
  const t = wb.getTable(TABELA); if (t) return t;
  let ws = wb.getWorksheet(ABA); if (!ws) ws = wb.addWorksheet(ABA);
  const cab = ws.getRange("A1").getResizedRange(0, COLS.length - 1);
  cab.setValues([COLS]);
  const nova = ws.addTable(cab, true); nova.setName(TABELA);
  ws.getRange("A:A").setColumnHidden(true);
  return nova;
}

function formatar(t: ExcelScript.Table) {
  DATAS.forEach(n => { const c = t.getColumnByName(n); if (c) c.getRangeBetweenHeaderAndTotal().setNumberFormat("dd/mm/yyyy hh:mm"); });
  const h = t.getColumnByName("Horas no cliente"); if (h) h.getRangeBetweenHeaderAndTotal().setNumberFormat("0.00");
}

function lerJson(s?: string): Linha[] {
  if (!s) return [];
  const x = JSON.parse(s) as Linha[] | { value: Linha[] };
  if (Array.isArray(x)) return x;
  return x && Array.isArray(x.value) ? x.value : [];
}

/** acha o campo pelo nome do cabeçalho, mesmo que o conector troque espaço por _x0020_ ou tire acentos */
function chave(s: string): string {
  return s.replace(/_x([0-9a-fA-F]{4})_/g, (m: string, h: string) => String.fromCharCode(parseInt(h, 16)))
    .normalize("NFD").replace(/[̀-ͯ]/g, "").toLowerCase().replace(/[^a-z0-9]/g, "");
}
function campo(o: Linha, nome: string): string | number | boolean | null {
  if (nome in o) return o[nome];
  const alvo = chave(nome);
  const k = Object.keys(o).find(x => chave(x) === alvo);
  return k === undefined ? null : o[k];
}
function txt(v: string | number | boolean | null): string { return v === null || v === undefined ? "" : String(v).trim(); }
function num(v: string | number | boolean | null): number | string {
  if (typeof v === "number") return v;
  let s = txt(v); if (!s) return "";
  if (s.indexOf(",") >= 0) s = s.replace(/\./g, "").replace(",", ".");
  const n = Number(s); return isNaN(n) ? txt(v) : n;
}
/** "13/12/2026 14:30" (como o Google mostra) ou número de data do Excel → número de data do Excel */
function data(v: string | number | boolean | null): number | string {
  if (typeof v === "number") return v;
  const s = txt(v); if (!s) return "";
  const m = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})(?:[ T]+(\d{1,2}):(\d{2})(?::(\d{2}))?)?$/);
  if (m) return Date.UTC(Number(m[3]), Number(m[2]) - 1, Number(m[1]), Number(m[4] || 0), Number(m[5] || 0), Number(m[6] || 0)) / 864e5 + 25569;
  const n = num(s); return typeof n === "number" ? n : s;
}
function mudou(a: string | number | boolean, b: string | number): boolean {
  if (typeof a === "number" && typeof b === "number") return Math.abs(a - b) > 1 / 1440;
  return String(a) !== String(b);
}
