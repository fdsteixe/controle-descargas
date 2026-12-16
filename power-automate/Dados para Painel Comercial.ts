/**
 * Dados para Painel Comercial — fica na planilha-banco. O Power Automate roda este script
 * e passa o resultado para o script "Atualizar Painel Comercial" do arquivo do comercial.
 * Só lê: não altera nada na planilha-banco.
 * Devolve só o necessário (sem PIN, CPF ou e-mail): veículos que estão no cliente
 * (chegada lançada e saída em branco).
 */
function main(workbook: ExcelScript.Workbook): string {
  const tc = workbook.getTable("tClientes"), tv = workbook.getTable("tViagens");
  if (!tc || !tv) throw new Error("Não achei as tabelas tClientes e tViagens nesta planilha.");

  const C = lerTabela(tc), V = lerTabela(tv);
  const viagem: { [v: string]: (string | number | boolean)[] } = {};
  const iv = (n: string) => V.cab.indexOf(n);
  V.linhas.forEach(l => { viagem[String(l[iv("Viagem")]).trim()] = l; });

  const ic = (n: string) => { const i = C.cab.indexOf(n); if (i < 0) throw new Error("Coluna não encontrada em Clientes: " + n); return i; };
  const linhas: (string | number)[][] = [];
  C.linhas.forEach(l => {
    const ch = l[ic("Chegada")], sa = l[ic("Saída")];
    if (typeof ch !== "number" || ch <= 0 || String(sa).trim() !== "") return;
    const v = String(l[ic("Viagem")]).trim(), x = viagem[v] || [];
    const pega = (n: string) => { const i = iv(n); return i >= 0 && x.length ? String(x[i] ?? "") : ""; };
    linhas.push([v, pega("Placa"), pega("Transportadora"), String(l[ic("Cliente")]), String(l[ic("Negócio")]), String(l[ic("Gerente")]), pega("Status"), ch]);
  });

  // horário de Brasília (UTC-3) para mostrar "Atualizado em"
  const b = new Date(Date.now() - 3 * 3600e3), z = (n: number) => String(n).padStart(2, "0");
  const quando = `${z(b.getUTCDate())}/${z(b.getUTCMonth() + 1)}/${b.getUTCFullYear()} ${z(b.getUTCHours())}:${z(b.getUTCMinutes())}`;
  return JSON.stringify({ atualizado: quando, linhas: linhas });
}

function lerTabela(t: ExcelScript.Table) {
  const cab = t.getHeaderRowRange().getValues()[0].map(x => String(x));
  const linhas = t.getRowCount() > 0 ? t.getRangeBetweenHeaderAndTotal().getValues() : [];
  return { cab: cab, linhas: linhas.filter(l => l.some(x => String(x).trim() !== "")) };
}
