/* Controle de Descargas — Histórico vindo do Google.
   Script do Excel Online (Automatizar → Novo script). Usado pelo fluxo do Power Automate.
   1ª chamada (viagensJson e clientesJson = "-"): devolve quantas linhas o fluxo pode pular no Google.
   2ª chamada (com as linhas do Google): grava só as viagens/clientes que ainda não estão na tabela.
   A tabela "HistDescargas" (aba "Historico") e a aba "Painel" são criadas sozinhas na primeira vez.
   Rodar à mão (Automatizar → Historico Descargas → Executar, com "-" nos dois campos) só conta e atualiza o painel. */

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
  const agora = Date.now() / 864e5 + 25569 - 3 / 24; // horário de Brasília
  if (!viagensJson && !clientesJson) { res.mensagem = "Contagem feita" + painel(workbook, tabela, agora); return res; }

  const viagens = lerJson(viagensJson), clientes = lerJson(clientesJson);
  const mV = new Map<string, Linha>();
  viagens.forEach(v => { const id = txt(campo(v, "Viagem")); if (id) mV.set(id, v); });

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
  res.mensagem = `${res.novos} linha(s) nova(s), ${res.atualizados} atualizada(s)` + (res.semViagem ? `, ${res.semViagem} esperando a viagem` : "") + painel(workbook, tabela, agora);
  return res;
}

/** atualiza a aba Painel sem nunca derrubar a cópia do histórico */
function painel(wb: ExcelScript.Workbook, t: ExcelScript.Table, agora: number): string {
  try { atualizarPainel(wb, t, agora); return "; painel atualizado"; }
  catch (e) { return "; painel NÃO atualizado: " + String(e); }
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

/* ===================== PAINEL GERENCIAL =====================
   Aba "Painel", recalculada a cada execução do script (o fluxo roda de hora em hora).
   Na linha 3 o usuário pode trocar: De / Até (em branco = últimos 30 dias), Meta em horas e
   o mínimo de entregas para o cliente entrar no ranking. */

const PAINEL = "Painel";
const AZUL = "#1F3B57", CINZA = "#EEF2F6", VERMELHO = "#C0392B", VERDE = "#1E8449";
type Valor = string | number | boolean;

interface Entrega {
  viagem: string; placa: string; tipo: string; transp: string; cliente: string; gerente: string; negocio: string;
  chegada: number; saida: number | null; horas: number | null; peso: number;
}
interface Grupo { nome: string; n: number; medidas: number[]; acima: number; diaria: number; total: number; }

function atualizarPainel(wb: ExcelScript.Workbook, tabela: ExcelScript.Table, agora: number) {
  let ws = wb.getWorksheet(PAINEL);
  if (!ws) ws = criarPainel(wb);

  // parâmetros da linha 3
  const p = ws.getRange("C3:I3").getValues()[0];
  const hoje = Math.floor(agora);
  const deU = data(p[0] as string | number), ateU = data(p[2] as string | number);
  const ate = typeof ateU === "number" ? Math.floor(ateU) : hoje;
  const de = typeof deU === "number" ? Math.floor(deU) : ate - 29;
  const meta = Number(p[4]) > 0 ? Number(p[4]) : 4;
  const minEnt = Number(p[6]) > 0 ? Math.floor(Number(p[6])) : 2;
  const dias = ate - de + 1;

  const todas = lerEntregas(tabela);
  const doPeriodo = (a: number, b: number) => todas.filter(e => e.chegada >= a && e.chegada < b + 1);
  const atual = doPeriodo(de, ate), anterior = doPeriodo(de - dias, de - 1);

  // limpa a área calculada (linhas 4 em diante) e os gráficos
  ws.getCharts().forEach(c => c.delete());
  ws.getRange("A4:Z2000").clear(ExcelScript.ClearApplyTo.all);
  ws.getRange("B2").setValues([[`Atualizado em ${dataTxt(agora, true)}   |   Período: ${dataTxt(de)} a ${dataTxt(ate)} (${dias} dias, comparado com os ${dias} dias anteriores)   |   ${todas.length} entregas no histórico`]]);

  // ---------- indicadores principais ----------
  const kA = kpis(atual, meta), kB = kpis(anterior, meta);
  const nomes = ["Viagens finalizadas", "Entregas (clientes)", "Tempo médio por entrega (h)", "Mediana (h)",
    `% acima da meta (${meta}h)`, "Entregas com diária (24h+)", "Horas paradas (total)", "Peso entregue (t)"];
  const piorSeSobe = [false, false, true, true, true, true, true, false];
  const fmt = ["0", "0", "0.0", "0.0", "0%", "0", "0", "#,##0.0"];
  let r = 4; // índice 0 = linha 1
  ws.getRangeByIndexes(r, 1, 1, 8).setValues([nomes]);
  ws.getRangeByIndexes(r + 1, 1, 1, 8).setValues([kA]);
  ws.getRangeByIndexes(r + 2, 1, 1, 8).setValues([kB.map(x => x)]);
  ws.getRangeByIndexes(r + 3, 1, 1, 8).setValues([kA.map((x, i) => variacao(x, kB[i]))]);
  ws.getRangeByIndexes(r, 0, 4, 1).setValues([[""], ["Período atual"], ["Período anterior"], ["Variação"]]);
  cabecalho(ws.getRangeByIndexes(r, 1, 1, 8)); ws.getRangeByIndexes(r, 1, 1, 8).getFormat().setWrapText(true);
  const vA = ws.getRangeByIndexes(r + 1, 1, 1, 8); vA.getFormat().getFont().setBold(true); vA.getFormat().getFont().setSize(16);
  vA.getFormat().getFill().setColor(CINZA); vA.getFormat().setHorizontalAlignment(ExcelScript.HorizontalAlignment.center);
  ws.getRangeByIndexes(r + 2, 1, 1, 8).getFormat().getFont().setColor("#7F8C8D");
  ws.getRangeByIndexes(r + 2, 1, 2, 8).getFormat().setHorizontalAlignment(ExcelScript.HorizontalAlignment.center);
  fmt.forEach((f, i) => ws!.getRangeByIndexes(r + 1, 1 + i, 2, 1).setNumberFormat(f));
  ws.getRangeByIndexes(r + 3, 1, 1, 8).setNumberFormat("+0%;-0%;0%");
  kA.forEach((x, i) => {
    const v = variacao(x, kB[i]); if (typeof v !== "number" || Math.abs(v) < 0.005) return;
    const ruim = piorSeSobe[i] ? v > 0 : v < 0;
    ws!.getRangeByIndexes(r + 3, 1 + i, 1, 1).getFormat().getFont().setColor(ruim ? VERMELHO : VERDE);
  });
  ws.getRangeByIndexes(r + 1, 0, 3, 1).getFormat().getFont().setItalic(true);
  r += 6;

  const comTempo = atual.filter(e => e.horas !== null);
  const linhaGrupo = (g: Grupo) => [g.nome, r1(media(g.medidas)), g.n, r1(mediana(g.medidas)), r1(Math.max(0, ...g.medidas)), g.medidas.length ? g.acima / g.medidas.length : 0, g.diaria, r1(g.total)];
  const cabGrupo = (nome: string) => [nome, "Média (h)", "Entregas", "Mediana (h)", "Máx (h)", "% acima meta", "Com diária", "Horas totais"];
  const fmtGrupo = ["@", "0.0", "0", "0.0", "0.0", "0%", "0", "0"];
  const graficos: { titulo: string; tipo: string; linha: number; n: number }[] = [];

  // ---------- clientes ----------
  const gCli = agrupar(comTempo, e => e.cliente, meta);
  const rank = gCli.filter(g => g.n >= minEnt).sort((a, b) => media(b.medidas) - media(a.medidas)).slice(0, 15);
  let ini = r;
  r = bloco(ws, r, `Clientes que mais demoram na descarga (média por entrega, mínimo ${minEnt} entregas)`, cabGrupo("Cliente"), rank.map(g => linhaGrupo(g)), fmtGrupo, meta);
  if (rank.length) graficos.push({ titulo: "Clientes que mais demoram (média em horas)", tipo: "barra", linha: ini + 2, n: Math.min(10, rank.length) });

  const tot = gCli.slice().sort((a, b) => b.total - a.total).slice(0, 10);
  r = bloco(ws, r, "Clientes com mais horas paradas no total (onde a espera pesa mais)",
    ["Cliente", "Horas totais", "Entregas", "Média (h)", "Com diária", "% acima meta"],
    tot.map(g => [g.nome, r1(g.total), g.n, r1(media(g.medidas)), g.diaria, g.medidas.length ? g.acima / g.medidas.length : 0]),
    ["@", "0", "0", "0.0", "0", "0%"], meta, 3);

  const piores = comTempo.slice().sort((a, b) => (b.horas || 0) - (a.horas || 0)).slice(0, 10);
  r = bloco(ws, r, "As 10 entregas mais demoradas do período",
    ["Cliente", "Horas", "Viagem", "Placa", "Transportadora", "Chegada", "Saída"],
    piores.map(e => [e.cliente, r1(e.horas || 0), e.viagem, e.placa, e.transp, e.chegada, e.saida === null ? "" : e.saida]),
    ["@", "0.0", "@", "@", "@", "dd/mm/yyyy hh:mm", "dd/mm/yyyy hh:mm"], meta, 1);

  // ---------- responsáveis e operação ----------
  const porMedia = (l: Grupo[]) => l.sort((a, b) => media(b.medidas) - media(a.medidas));
  ini = r;
  const gGer = porMedia(agrupar(comTempo, e => e.gerente || "(sem gerente)", meta));
  r = bloco(ws, r, "Por gerente (do cliente)", cabGrupo("Gerente"), gGer.map(g => linhaGrupo(g)), fmtGrupo, meta);
  if (gGer.length) graficos.push({ titulo: "Tempo médio por gerente (h)", tipo: "barra", linha: ini + 2, n: Math.min(12, gGer.length) });
  r = bloco(ws, r, "Por negócio", cabGrupo("Negócio"), porMedia(agrupar(comTempo, e => e.negocio || "(sem negócio)", meta)).map(g => linhaGrupo(g)), fmtGrupo, meta);
  r = bloco(ws, r, "Por transportadora", cabGrupo("Transportadora"), porMedia(agrupar(comTempo, e => e.transp || "(sem transportadora)", meta)).slice(0, 15).map(g => linhaGrupo(g)), fmtGrupo, meta);
  r = bloco(ws, r, "Por tipo de veículo", cabGrupo("Tipo de veículo"), porMedia(agrupar(comTempo, e => e.tipo || "(sem tipo)", meta)).map(g => linhaGrupo(g)), fmtGrupo, meta);

  const SEM = ["Domingo", "Segunda", "Terça", "Quarta", "Quinta", "Sexta", "Sábado"];
  const gDia = agrupar(comTempo, e => SEM[diaSemana(e.chegada)], meta);
  r = bloco(ws, r, "Por dia da semana da chegada", cabGrupo("Dia"), [1, 2, 3, 4, 5, 6, 0].map(i => gDia.find(g => g.nome === SEM[i])).filter(g => !!g).map(g => linhaGrupo(g as Grupo)), fmtGrupo, meta);

  const FAIXA_H = ["00h–06h", "06h–09h", "09h–12h", "12h–15h", "15h–18h", "18h–24h"], LIM_H = [6, 9, 12, 15, 18, 24];
  const gHora = agrupar(comTempo, e => { const h = (e.chegada - Math.floor(e.chegada)) * 24; return FAIXA_H[LIM_H.findIndex(l => h < l + 1e-9)]; }, meta);
  r = bloco(ws, r, "Por horário de chegada no cliente (ajuda a planejar janelas de entrega)", cabGrupo("Chegada entre"),
    FAIXA_H.map(f => gHora.find(g => g.nome === f)).filter(g => !!g).map(g => linhaGrupo(g as Grupo)), fmtGrupo, meta);

  // ---------- distribuição e evolução ----------
  const FX = ["Até 2h", "2h a 4h", "4h a 8h", "8h a 24h", "24h ou mais (diária)"], LX = [2, 4, 8, 24, 1e9];
  const cont = FX.map(() => 0); comTempo.forEach(e => { cont[LX.findIndex(l => (e.horas || 0) < l)]++; });
  ini = r;
  r = bloco(ws, r, "Distribuição do tempo de espera", ["Faixa", "Entregas", "% do total"],
    FX.map((f, i) => [f, cont[i], comTempo.length ? cont[i] / comTempo.length : 0]), ["@", "0", "0%"], meta, -1);
  if (comTempo.length) graficos.push({ titulo: "Entregas por faixa de espera", tipo: "coluna", linha: ini + 2, n: FX.length });

  const seg = ate - ((diaSemana(ate) + 6) % 7); // segunda-feira da semana do "Até"
  const semanas: Valor[][] = [];
  for (let s = 11; s >= 0; s--) {
    const a = seg - 7 * s, l = todas.filter(e => e.horas !== null && e.chegada >= a && e.chegada < a + 7), m = l.map(e => e.horas as number);
    semanas.push([dataTxt(a).slice(0, 5), l.length ? r1(media(m)) : "", l.length, l.length ? m.filter(h => h >= meta).length / l.length : 0, m.filter(h => h >= 24).length]);
  }
  ini = r;
  r = bloco(ws, r, "Evolução semanal (últimas 12 semanas, semana começando na segunda)", ["Semana de", "Média (h)", "Entregas", "% acima meta", "Com diária"],
    semanas, ["@", "0.0", "0", "0%", "0"], meta);
  graficos.push({ titulo: "Tempo médio por semana (h)", tipo: "linha", linha: ini + 2, n: 12 });

  // gráficos à direita
  let gy = 4;
  graficos.forEach(g => {
    const fonte = ws!.getRangeByIndexes(g.linha, 1, g.n, 2);
    // (o Office Scripts não deixa guardar o tipo do gráfico numa variável)
    const ch = g.tipo === "linha" ? ws!.addChart(ExcelScript.ChartType.lineMarkers, fonte, ExcelScript.ChartSeriesBy.columns)
      : g.tipo === "coluna" ? ws!.addChart(ExcelScript.ChartType.columnClustered, fonte, ExcelScript.ChartSeriesBy.columns)
      : ws!.addChart(ExcelScript.ChartType.barClustered, fonte, ExcelScript.ChartSeriesBy.columns);
    ch.getTitle().setText(g.titulo); ch.getLegend().setVisible(false);
    ch.setPosition(`K${gy + 1}`, `R${gy + 18}`); gy += 20;
  });
}

function criarPainel(wb: ExcelScript.Workbook): ExcelScript.Worksheet {
  const ws = wb.addWorksheet(PAINEL);
  ws.setPosition(0); ws.setShowGridlines(false); ws.setTabColor(AZUL);
  ws.getRange("B1").setValues([["Painel de Descargas — tempo de espera nos clientes"]]);
  const t = ws.getRange("B1").getFormat().getFont(); t.setBold(true); t.setSize(18); t.setColor(AZUL);
  ws.getRange("B2").getFormat().getFont().setItalic(true);
  ws.getRange("B3:I3").setValues([["Período De:", "", "Até:", "", "Meta (horas):", 4, "Mín. entregas:", 2]]);
  ws.getRange("C3").setNumberFormat("dd/mm/yyyy"); ws.getRange("E3").setNumberFormat("dd/mm/yyyy");
  ["C3", "E3", "G3", "I3"].forEach(a => { const f = ws.getRange(a).getFormat(); f.getFill().setColor("#FFF4CC"); f.getFont().setBold(true); });
  ws.getRange("B3:I3").getFormat().setHorizontalAlignment(ExcelScript.HorizontalAlignment.center);
  ws.getRange("A:A").getFormat().setColumnWidth(95);
  ws.getRange("B:B").getFormat().setColumnWidth(210);
  ws.getRange("C:I").getFormat().setColumnWidth(92);
  return ws;
}

/** escreve título + cabeçalho + linhas; devolve a próxima linha livre. colMedia = coluna (0-based) comparada com a meta */
function bloco(ws: ExcelScript.Worksheet, r: number, titulo: string, cab: Valor[], linhas: Valor[][], fmts: string[], meta: number, colMedia: number = 1): number {
  const tt = ws.getRangeByIndexes(r, 1, 1, 1); tt.setValues([[titulo]]);
  tt.getFormat().getFont().setBold(true); tt.getFormat().getFont().setSize(13); tt.getFormat().getFont().setColor(AZUL);
  const h = ws.getRangeByIndexes(r + 1, 1, 1, cab.length); h.setValues([cab]); cabecalho(h);
  if (!linhas.length) { ws.getRangeByIndexes(r + 2, 1, 1, 1).setValues([["Sem dados no período"]]); ws.getRangeByIndexes(r + 2, 1, 1, 1).getFormat().getFont().setItalic(true); return r + 4; }
  // formato antes do valor: assim "21/09" fica texto e não vira data
  fmts.forEach((f, i) => ws.getRangeByIndexes(r + 2, 1 + i, linhas.length, 1).setNumberFormat(f));
  ws.getRangeByIndexes(r + 2, 1, linhas.length, cab.length).setValues(linhas);
  linhas.forEach((l, i) => { if (i % 2) ws.getRangeByIndexes(r + 2 + i, 1, 1, cab.length).getFormat().getFill().setColor(CINZA); });
  if (colMedia >= 0) linhas.forEach((l, i) => { const v = l[colMedia]; if (typeof v === "number" && v >= meta) ws.getRangeByIndexes(r + 2 + i, 1 + colMedia, 1, 1).getFormat().getFont().setColor(VERMELHO); });
  return r + 2 + linhas.length + 2;
}
function cabecalho(rg: ExcelScript.Range) {
  const f = rg.getFormat(); f.getFill().setColor(AZUL); f.getFont().setColor("#FFFFFF"); f.getFont().setBold(true);
}

function lerEntregas(t: ExcelScript.Table): Entrega[] {
  if (t.getRowCount() === 0) return [];
  const cab = t.getHeaderRowRange().getValues()[0].map(x => String(x));
  const i = (n: string) => cab.indexOf(n), corpo = t.getRangeBetweenHeaderAndTotal().getValues();
  const iCh = i("Chegada"), iSa = i("Saída"), iH = i("Horas no cliente");
  const s = (r: Valor[], n: string) => { const k = i(n); return k < 0 ? "" : String(r[k]).trim(); };
  const lista: Entrega[] = [];
  corpo.forEach(r => {
    if (!s(r, "Chave")) return;
    const ch = r[iCh], sa = r[iSa], hh = iH >= 0 ? r[iH] : "";
    if (typeof ch !== "number") return;
    const saida = typeof sa === "number" ? sa : null;
    const horas = typeof hh === "number" ? hh : (saida !== null ? (saida - ch) * 24 : null);
    const primeiro = (x: string) => x.split(/[,;|]/)[0].trim();
    lista.push({
      viagem: s(r, "Viagem"), placa: s(r, "Placa"), tipo: s(r, "Tipo veículo"), transp: s(r, "Transportadora"), cliente: s(r, "Cliente") || "(sem nome)",
      gerente: s(r, "Gerente (cliente)") || primeiro(s(r, "Gerentes")), negocio: s(r, "Negócio (cliente)") || primeiro(s(r, "Negócios")),
      chegada: ch, saida, horas: horas !== null && horas >= 0 ? horas : null, peso: Number(r[i("Peso líquido")]) || 0
    });
  });
  return lista;
}

function kpis(l: Entrega[], meta: number): number[] {
  const m = l.filter(e => e.horas !== null).map(e => e.horas as number);
  return [new Set(l.map(e => e.viagem)).size, l.length, r1(media(m)), r1(mediana(m)), m.length ? m.filter(h => h >= meta).length / m.length : 0,
    m.filter(h => h >= 24).length, Math.round(m.reduce((a, b) => a + b, 0)), Math.round(l.reduce((a, e) => a + e.peso, 0) / 100) / 10];
}
function agrupar(l: Entrega[], chaveDe: (e: Entrega) => string, meta: number): Grupo[] {
  const m = new Map<string, Grupo>();
  l.forEach(e => {
    const k = chaveDe(e); let g = m.get(k);
    if (!g) { g = { nome: k, n: 0, medidas: [], acima: 0, diaria: 0, total: 0 }; m.set(k, g); }
    g.n++; const h = e.horas as number; g.medidas.push(h); g.total += h; if (h >= meta) g.acima++; if (h >= 24) g.diaria++;
  });
  return Array.from(m.values());
}
function media(a: number[]): number { return a.length ? a.reduce((x, y) => x + y, 0) / a.length : 0; }
function mediana(a: number[]): number { if (!a.length) return 0; const s = a.slice().sort((x, y) => x - y), k = Math.floor(s.length / 2); return s.length % 2 ? s[k] : (s[k - 1] + s[k]) / 2; }
function r1(x: number): number { return Math.round(x * 10) / 10; }
function variacao(a: number, b: number): number | string { return b ? (a - b) / b : ""; }
function diaSemana(serial: number): number { return (Math.floor(serial) + 6) % 7; } // 0 = domingo (serial 1 = 01/01/1900, domingo)
function dataTxt(serial: number, hora: boolean = false): string {
  const d = new Date(Math.round((serial - 25569) * 864e5)), z = (n: number) => String(n).padStart(2, "0");
  return `${z(d.getUTCDate())}/${z(d.getUTCMonth() + 1)}/${d.getUTCFullYear()}` + (hora ? ` ${z(d.getUTCHours())}:${z(d.getUTCMinutes())}` : "");
}
