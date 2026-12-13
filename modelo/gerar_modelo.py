"""Gera a planilha-modelo do app (banco de dados) a partir da planilha de referência.
Uso: python gerar_modelo.py <Controle_Descargas.xlsx> <saida.xlsx>"""
import sys, openpyxl
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter
ref, saida = sys.argv[1], sys.argv[2]
src = openpyxl.load_workbook(ref, data_only=True, read_only=True)
VC = ["Viagem","Placa","Tipo veículo","Transportadora","Operador","Negócios","Gerentes","Status","Status manual","NF primeira","NF última","Qtd NFs","Peso líquido","Início real","Atualizado em","Finalizada em"]
CC = ["Chave","Viagem","Seq","Cliente","Negócio","Gerente","Supervisor","Item principal","Qtd NFs","Peso líquido","Chegada","Saída","Chegada por","Saída por","Obs"]
def limpa(v):
    if isinstance(v, str): v = v.replace("\xa0", " ").strip()
    return v
# negócios do cadastro de itens
itens = list(src["BASE ITENS"].iter_rows(values_only=True))
h = list(itens[0]); jn = h.index("NEGOCIO AGRUP")
negs = sorted({limpa(r[jn]) for r in itens[1:] if r[jn] and str(r[jn]).strip()})
DIR = {"ALIM. PREP.": "Nelson Gabriel Fecher Junior", "IN NATURA": "Luiz Claudio Dias De Oliveira"}
TAB = [
  ("tViagens","Viagens",VC,[]), ("tClientes","Clientes",CC,[]), ("tHistViagens","Hist_Viagens",VC,[]), ("tHistClientes","Hist_Clientes",CC,[]),
  ("tVeiculos","Cad_Veiculos",["Placa","Tipo","Transportadora"],[]), ("tTransportadoras","Cad_Transportadoras",["Transportadora"],[]),
  ("tGerentes","Cad_Gerentes",["Gerente","Diretor"],[]), ("tNegocios","Cad_Negocios",["Negócio","Diretor fixo"],[[n, DIR.get(n,"")] for n in negs]),
  ("tStatus","Cad_Status",["Status"],[[s] for s in ["Em rota","Aguardando descarga","Descarregando","Retido","Devolução","Finalizada"]]),
  ("tSupervisorGerente","Cad_Supervisores",["Supervisor","Gerente"],[]), ("tItens","Cad_Itens",["Cd Item","Descrição","Negócio"],[]),
  ("tEquipe","Equipe",["Nome","PIN","Perfil"],[]), ("tConfig","Config",["Parâmetro","Valor"],[["Alerta (horas no cliente)",4],["Última importação",None]]),
]
wb = openpyxl.Workbook(); ws0 = wb.active; ws0.title = "LEIA-ME"
txt = ["Controle de Descargas — banco de dados do suplemento",
  "",
  "Abra esta planilha no Excel Online (SharePoint/OneDrive) e use o suplemento Controle de Descargas (painel lateral).",
  "Não renomeie as abas nem as tabelas. Não apague colunas.",
  "",
  "Abas-base (pré-carregadas; pode colar versões novas por cima, mantendo os cabeçalhos):",
  "  ESTRUTURA COMERCIAL — NM_SUPERVISOR → NM_TATICO (gerente) e a grade DIRETOR / GERENTE",
  "  BASE ITENS — Cd Item → NEGOCIO AGRUP (negócio do cliente = negócio do item de maior peso)",
  "  BASE VEÍCULOS — PLACA → TIPOVEÍCULO e TRANSPORTADOR",
  "",
  "Abas Cad_*: complementos feitos pelo painel (valem mais que as abas-base).",
  "Viagens / Clientes: viagens em andamento. Hist_*: finalizadas. Equipe: usuários (PIN guardado em código).",
  "A única importação do dia a dia é a base Ravex, pelo painel (Importar base)."]
for i, t in enumerate(txt, 1): ws0.cell(i, 1, t)
ws0["A1"].font = Font(bold=True, size=14, color="1B2952"); ws0.column_dimensions["A"].width = 120
for nome, aba, cols, linhas in TAB:
    ws = wb.create_sheet(aba)
    ws.append(cols)
    for l in (linhas or [[None]*len(cols)]): ws.append(list(l) + [None]*(len(cols)-len(l)))
    ult = max(2, 1 + len(linhas))
    t = Table(displayName=nome, ref=f"A1:{get_column_letter(len(cols))}{ult}")
    t.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showRowStripes=True); ws.add_table(t)
    for j in range(1, len(cols)+1): ws.column_dimensions[get_column_letter(j)].width = 18
for aba in ["ESTRUTURA COMERCIAL","BASE ITENS","BASE VEÍCULOS"]:
    ws = wb.create_sheet(aba); n = 0
    for r in src[aba].iter_rows(values_only=True):
        r = [limpa(v) for v in r]
        if n and not any(v not in (None, "") for v in r): continue
        ws.append(r); n += 1
    for c in ws[1]: c.font = Font(bold=True, color="FFFFFF"); c.fill = PatternFill("solid", fgColor="1B2952")
    ws.freeze_panes = "A2"
    print(aba, n - 1, "linhas")
wb.save(saida); print("ok", saida, "negócios:", negs)
