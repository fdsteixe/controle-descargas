/**
 * Zerar dados de teste — Controle de Descargas (planilha-banco do suplemento)
 * Apaga as viagens (em andamento e histórico), os valores de diária e a data da última importação,
 * para entregar a planilha do zero para a equipe.
 * NÃO mexe em: Cad_Status, Equipe, Cad_Supervisores, Cad_Itens, ESTRUTURA COMERCIAL,
 * BASE ITENS, BASE VEÍCULOS e no alerta de horas.
 *
 * Antes de rodar: feche o suplemento e faça uma cópia da planilha.
 */

// Mude para true para apagar também os cadastros complementares
// (Cad_Veiculos, Cad_Transportadoras, Cad_Gerentes e Cad_Negocios).
const APAGAR_CADASTROS = false;

function main(workbook: ExcelScript.Workbook): string {
  const viagens = ["tViagens", "tClientes", "tHistViagens", "tHistClientes", "tDiarias", "tValorPlaca"];
  const cadastros = ["tVeiculos", "tTransportadoras", "tGerentes", "tNegocios"];
  const alvo = APAGAR_CADASTROS ? viagens.concat(cadastros) : viagens;
  const feito: string[] = [];

  for (const nome of alvo) {
    const t = workbook.getTable(nome);
    if (!t) { feito.push(nome + ": não encontrada"); continue; }
    const n = t.getRowCount();
    if (n > 0) t.deleteRowsAt(0, n);
    feito.push(t.getWorksheet().getName() + ": " + n + " linhas apagadas");
  }

  // Config: só limpa o valor de "Última importação"
  const cfg = workbook.getTable("tConfig");
  if (cfg && cfg.getRowCount() > 0) {
    const rg = cfg.getRangeBetweenHeaderAndTotal();
    const v = rg.getValues();
    for (let i = 0; i < v.length; i++) {
      const k = String(v[i][0]).toUpperCase();
      if (k.indexOf("IMPORTA") >= 0) { rg.getCell(i, 1).setValue(""); feito.push("Config: última importação apagada"); }
    }
  }

  const msg = "Planilha zerada. " + feito.join(" | ");
  console.log(msg);
  return msg;
}
