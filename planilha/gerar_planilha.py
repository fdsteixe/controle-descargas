"""Gera a planilha simples do Controle de Descargas.
Uso: python gerar_planilha.py <referencia.xlsx> <saida.xlsx> [--teste]
--teste: coloca viagens de exemplo e um RESUMO pronto (para conferir as fórmulas no LibreOffice)."""
import sys, os, datetime
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import openpyxl
from openpyxl.worksheet.table import Table, TableStyleInfo, TableColumn, TableFormula
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter as L
from definicoes import *

ref, saida = sys.argv[1], sys.argv[2]; TESTE = "--teste" in sys.argv
src = openpyxl.load_workbook(ref, data_only=True, read_only=True)
NAVY, HEAD = "1B2952", "404040"
FMT_DT = "dd/mm/yyyy hh:mm"
def limpa(v): return v.replace("\xa0", " ").strip() if isinstance(v, str) else v
def tabela(ws, nome, cols, linhas, c0=1, r0=1, formulas=None, estilo="TableStyleMedium2"):
    """cria tabela com cabeçalho em (r0,c0). formulas = {col: formula_arquivo} viram colunas calculadas"""
    for j, c in enumerate(cols): ws.cell(r0, c0 + j, c)
    rows = linhas or [[None]*len(cols)]
    for i, l in enumerate(rows):
        for j, c in enumerate(cols):
            v = l[j] if j < len(l) else None
            if formulas and c in formulas: v = "=" + formulas[c]
            ws.cell(r0 + 1 + i, c0 + j, v)
    ref = f"{L(c0)}{r0}:{L(c0+len(cols)-1)}{r0+len(rows)}"
    t = Table(displayName=nome, ref=ref); t.tableStyleInfo = TableStyleInfo(name=estilo, showRowStripes=True)
    t._initialise_columns()
    for tc, c in zip(t.tableColumns, cols): tc.name = c
    if formulas:
        for tc in t.tableColumns:
            if tc.name in formulas: tc.calculatedColumnFormula = TableFormula(attr_text=formulas[tc.name])
    ws.add_table(t); return t

wb = openpyxl.Workbook()
# ---------- LEIA-ME ----------
ws = wb.active; ws.title = "LEIA-ME"
txt = ["Controle de Descargas — planilha da equipe de monitoramento (CD Duque de Caxias)", "",
 "CONTROLE: uma linha por viagem + cliente. Digite Chegada e Saída na própria célula (ex.: 12/12 08:30). Atalhos: Ctrl+; = data de hoje, Ctrl+Shift+; = hora agora.",
 "   Status: escolha na lista. Placa, Transportadora, Negócio resumo e Gerente resumo podem ser corrigidos na célula (corrija em todas as linhas da viagem).",
 "   Colunas cinza são calculadas — não digite nelas. Situação mostra Aguardando/Entregue e avisos (⚠).",
 "   Cada monitor filtra as suas viagens em Exibir → Modo de Exibição de Planilha → Novo (o filtro não muda a tela dos outros).",
 "RESUMO: veículos aguardando agora por negócio, diretor e gerente. Cada veículo conta 1 vez, no negócio e gerente de maior peso da carga (colunas Negócio resumo / Gerente resumo).",
 "HISTÓRICO: viagens finalizadas (todas as linhas com Saída lançada, ou Status Finalizada para cliente cancelado/sem descarga). Para reabrir, escreva SIM na coluna Reabrir e rode o script Atualizar histórico.",
 "BASE: cole aqui a base Ravex (cabeçalho na linha 1) e rode Automatizar → Importar Ravex. A única importação do dia a dia.",
 "Scripts (guia Automatizar): Importar Ravex · Atualizar histórico (também roda sozinho pelo Power Automate).",
 "CADASTROS: complementos (placas, transportadoras, gerente→diretor, supervisor→gerente, itens). Valem mais que as abas-base.",
 "Abas-base pré-carregadas: ESTRUTURA COMERCIAL, BASE ITENS, BASE VEÍCULOS (pode colar versões novas, mantendo os cabeçalhos).",
 "CONFIG: alerta de horas no cliente (amarelo acima, vermelho 24h+). LISTAS: gerada pelos scripts — não editar.",
 "Não renomeie abas, tabelas ou colunas."]
for i, t in enumerate(txt, 1): ws.cell(i, 1, t)
ws["A1"].font = Font(bold=True, size=14, color=NAVY); ws.column_dimensions["A"].width = 160

# ---------- CONTROLE ----------
wc = wb.create_sheet("CONTROLE", 1)
form = {c: formula(c, "arquivo") for c, t in COLS if t == "f"}
amostra = []
if TESTE:
    agora = datetime.datetime.now().replace(second=0, microsecond=0); H = datetime.timedelta(hours=1)
    def lin(**k):
        r = [None]*len(NOMES)
        for c, v in k.items(): r[NOMES.index(c.replace("_", " "))] = v
        return r
    amostra = [  # viagem 1: 2 clientes, 1º entregue, 2º aguardando há 30h
      lin(Viagem=1001, Seq=1, Cliente="CLI A", Operador="ANA", Placa="SRR9F80", Transportadora="TRANSPORTADORA ASS COELHO LTDA", Chegada=agora-40*H, Saída=agora-35*H, **{"Negócio resumo":"ALIM. PREP.","Gerente resumo":"Max Araujo De Souza","Chave":"1001|CLI A"}),
      lin(Viagem=1001, Seq=2, Cliente="CLI B", Operador="ANA", Placa="SRR9F80", Transportadora="TRANSPORTADORA ASS COELHO LTDA", Chegada=agora-30*H, **{"Negócio resumo":"ALIM. PREP.","Gerente resumo":"Max Araujo De Souza","Chave":"1001|CLI B"}),
      # viagem 2: 2 clientes aguardando ao mesmo tempo (conta 1 vez, o mais antigo), IN NATURA
      lin(Viagem=1002, Seq=1, Cliente="CLI C", Operador="BIA", Placa="XXX0000", Transportadora="Nova Transp", Chegada=agora-5*H, **{"Negócio resumo":"IN NATURA","Gerente resumo":"BRUNO EYMARD COIMBRA AZEVEDO","Chave":"1002|CLI C"}),
      lin(Viagem=1002, Seq=2, Cliente="CLI D", Operador="BIA", Placa="XXX0000", Transportadora="Nova Transp", Chegada=agora-2*H, **{"Negócio resumo":"IN NATURA","Gerente resumo":"BRUNO EYMARD COIMBRA AZEVEDO","Chave":"1002|CLI D"}),
      # viagem 3: sem placa, a chegar
      lin(Viagem=1003, Seq=1, Cliente="CLI E", Operador="ANA", **{"Negócio resumo":"M. LEVE","Gerente resumo":"Gabriel Rey Buriche","Chave":"1003|CLI E"}),
      # viagem 4: saída antes da chegada (erro) e 1 h aguardando
      lin(Viagem=1004, Seq=1, Cliente="CLI F", Operador="BIA", Placa="SRR9F80", Transportadora="TRANSPORTADORA ASS COELHO LTDA", Chegada=agora-H, Saída=agora-2*H, **{"Negócio resumo":"ALIM. PREP.","Gerente resumo":"Cesar Antonio Bruno De Oliveira","Chave":"1004|CLI F"}),
      lin(Viagem=1005, Seq=1, Cliente="CLI G", Operador="BIA", Placa="SRR9F80", Transportadora="TRANSPORTADORA ASS COELHO LTDA", Chegada=agora-150*H, **{"Negócio resumo":"KIT","Gerente resumo":"Gabriel Rey Buriche","Chave":"1005|CLI G"}),
    ]
tabela(wc, "tControle", NOMES, amostra, formulas=form)
cinza = PatternFill("solid", fgColor="E7E9EE")
for j, (c, t) in enumerate(COLS, 1):
    wc.column_dimensions[L(j)].width = {"Cliente":34,"Obs":28,"Transportadora":26,"Gerente resumo":26,"Gerente do cliente":26,"Diretor":26,"Situação":20,"Alerta cadastro":26,"Chave":30}.get(c, 14)
    hdr = wc.cell(1, j); hdr.alignment = Alignment(wrap_text=True, vertical="center")
    if t == "f": hdr.fill = PatternFill("solid", fgColor="6B7280")
    for r in range(2, 3 + len(amostra)):
        if t == "d": wc.cell(r, j).number_format = FMT_DT
        if t == "f": wc.cell(r, j).fill = cinza
wc.freeze_panes = "D2"; wc.row_dimensions[1].height = 32
col = {c: L(i+1) for i, c in enumerate(NOMES)}
N = 5000
dv = DataValidation(type="list", formula1='"' + ",".join(STATUS) + '"', allow_blank=True); dv.add(f"{col['Status']}2:{col['Status']}{N}"); wc.add_data_validation(dv)
ch, sa = col["Chegada"], col["Saída"]
dv1 = DataValidation(type="custom", formula1=f"OR({ch}2=\"\",AND(ISNUMBER({ch}2),{ch}2<=NOW()+0.01))", allow_blank=True, showErrorMessage=True,
                     errorTitle="Chegada", error="Digite data e hora (ex.: 12/12 08:30), sem horário no futuro."); dv1.add(f"{ch}2:{ch}{N}"); wc.add_data_validation(dv1)
dv2 = DataValidation(type="custom", formula1=f"OR({sa}2=\"\",AND(ISNUMBER({sa}2),ISNUMBER({ch}2),{sa}2>={ch}2,{sa}2<=NOW()+0.01))", allow_blank=True, showErrorMessage=True,
                     errorTitle="Saída", error="A saída precisa de chegada, não pode ser antes da chegada nem no futuro."); dv2.add(f"{sa}2:{sa}{N}"); wc.add_data_validation(dv2)
for c in ("Chegada","Saída","Início real","Atualizado em"): 
    for r in range(2, N): pass
# cores do tempo
si, te, ho, al = col["Situação"], col["Tempo no cliente"], col["Horas no cliente"], col["Alerta cadastro"]
rng = f"{te}2:{te}{N}"
wc.conditional_formatting.add(rng, FormulaRule(formula=[f'AND(${si}2="Aguardando",${ho}2>=24)'], fill=PatternFill("solid", fgColor="FBEAE8"), font=Font(bold=True, color="B4362F"), stopIfTrue=True))
wc.conditional_formatting.add(rng, FormulaRule(formula=[f'AND(${si}2="Aguardando",${ho}2>=CONFIG!$B$2)'], fill=PatternFill("solid", fgColor="FDF3E1"), font=Font(bold=True, color="8A5A06"), stopIfTrue=True))
wc.conditional_formatting.add(rng, FormulaRule(formula=[f'${si}2="Aguardando"'], fill=PatternFill("solid", fgColor="E7F6EA"), font=Font(bold=True, color="2F9E44")))
wc.conditional_formatting.add(f"{si}2:{si}{N}", FormulaRule(formula=[f'LEFT(${si}2,1)="⚠"'], font=Font(bold=True, color="B4362F")))
wc.conditional_formatting.add(f"{al}2:{al}{N}", FormulaRule(formula=[f'${al}2<>""'], font=Font(bold=True, color="B4362F")))

# ---------- RESUMO ----------
wr = wb.create_sheet("RESUMO", 2)
wr["A1"] = "PENDENTES DE DESCARGA"; wr["A1"].font = Font(bold=True, size=16, color=NAVY)
wr["A2"] = "Rode o script Importar Ravex para montar o resumo."
def resumo(ws, grupos):
    """grupos = {'neg': [neg], 'dir': [(neg, dir)], 'ger': [(neg, ger)]} — mesma montagem do script"""
    r = 4
    for tipo, tit, rot2 in (("neg","TOTAL POR NEGÓCIO",""),("dir","POR DIRETOR","DIRETOR"),("ger","POR GERENTE","GERENTE")):
        ws.cell(r, 1, tit); r += 1
        for j, h in enumerate(["NEGÓCIO", rot2] + DIAS + ["Total", "Maior espera"], 1): ws.cell(r, j, h)
        r += 1
        itens = [((x, "") if tipo == "neg" else x) for x in grupos[tipo]] + ([("__tot", "")] if tipo == "neg" else [])
        for neg, nome in itens:
            tt = "tot" if neg == "__tot" else tipo
            ws.cell(r, 1, "Total Geral" if neg == "__tot" else neg); ws.cell(r, 2, nome)
            for k in range(7): ws.cell(r, 3 + k, f_resumo(tt, r, k, "arquivo"))
            ws.cell(r, 10, f_resumo(tt, r, "tot", "arquivo")); ws.cell(r, 12, f_resumo(tt, r, "max", "arquivo")); ws.cell(r, 11, f_tempo(f"L{r}"))
            r += 1
        r += 1
if TESTE: resumo(wr, {"neg": ["ALIM. PREP.","IN NATURA","KIT","M. LEVE"], "dir": [("ALIM. PREP.","Nelson Gabriel Fecher Junior"),("IN NATURA","Luiz Claudio Dias De Oliveira"),("KIT","SEM DIRETOR")],
                      "ger": [("ALIM. PREP.","Max Araujo De Souza"),("ALIM. PREP.","Cesar Antonio Bruno De Oliveira"),("IN NATURA","BRUNO EYMARD COIMBRA AZEVEDO"),("KIT","Gabriel Rey Buriche")]})

# ---------- HISTÓRICO ----------
wh = wb.create_sheet("HISTÓRICO", 3)
tabela(wh, "tHistorico", NOMES + HIST_EXTRA, [])
for j in range(1, len(NOMES) + 3): wh.column_dimensions[L(j)].width = 14
wh.freeze_panes = "D2"

# ---------- BASE (colar Ravex) ----------
wbz = wb.create_sheet("BASE", 4)
wbz["A1"] = "Cole aqui a base Ravex (Ctrl+V na célula A1, com o cabeçalho) e rode Automatizar → Importar Ravex."

# ---------- CONFIG ----------
wcf = wb.create_sheet("CONFIG")
for r, (a, b) in enumerate([("Configurações", None), ("Alerta (horas no cliente)", 4), ("Última importação", None), ("Última atualização do histórico", None), ("Mensagem do último script", None)], 1):
    wcf.cell(r, 1, a); wcf.cell(r, 2, b)
wcf["A1"].font = Font(bold=True, size=14, color=NAVY); wcf["B3"].number_format = wcf["B4"].number_format = FMT_DT
wcf.column_dimensions["A"].width = 34; wcf.column_dimensions["B"].width = 40
itens = list(src["BASE ITENS"].iter_rows(values_only=True)); jn = list(itens[0]).index("NEGOCIO AGRUP")
negs = sorted({limpa(r[jn]) for r in itens[1:] if r[jn] and str(r[jn]).strip()})
tabela(wcf, "tNegocios", ["Negócio","Diretor fixo"], [[n, DIR_FIXO.get(n, "")] for n in negs], c0=4, r0=1)
wcf.column_dimensions["D"].width = 18; wcf.column_dimensions["E"].width = 32

# ---------- CADASTROS (complementos) ----------
wk = wb.create_sheet("CADASTROS")
blocos = [("tCadVeiculos",["Placa","Tipo","Transportadora"]), ("tCadTransportadoras",["Transportadora"]), ("tCadGerentes",["Gerente","Diretor"]),
          ("tCadSupervisores",["Supervisor","Gerente"]), ("tCadItens",["Cd Item","Descrição","Negócio"])]
c0 = 1
for nome, cols in blocos:
    tabela(wk, nome, cols, [], c0=c0, r0=2); wk.cell(1, c0, {"tCadVeiculos":"Placas (complementa BASE VEÍCULOS)","tCadTransportadoras":"Transportadoras","tCadGerentes":"Gerente → diretor","tCadSupervisores":"Supervisor → gerente","tCadItens":"Item → negócio"}[nome]).font = Font(bold=True, color=NAVY)
    for j in range(len(cols)): wk.column_dimensions[L(c0 + j)].width = 22
    c0 += len(cols) + 1

# ---------- LISTAS (gerada) ----------
wl = wb.create_sheet("LISTAS")
vei = list(src["BASE VEÍCULOS"].iter_rows(values_only=True)); hv = [str(x or "").strip().upper() for x in vei[0]]
ip, it_, itr = hv.index("PLACA"), hv.index("TIPOVEÍCULO"), hv.index("TRANSPORTADOR")
placas, vis = [], set()
for r in vei[1:]:
    p = str(limpa(r[ip]) or "").upper()
    if p and p not in vis: vis.add(p); placas.append([p, limpa(r[it_]) or "", limpa(r[itr]) or ""])
transp = sorted({x[2] for x in placas if x[2]})
est = list(src["ESTRUTURA COMERCIAL"].iter_rows(values_only=True)); he = [str(x or "").strip().upper() for x in est[0]]
ig, idr = he.index("GERENTE"), he.index("DIRETOR")
dirs = []; vis = set()
for r in est[1:]:
    g = limpa(r[ig]) if ig < len(r) else None
    if g and str(g).upper() not in vis: vis.add(str(g).upper()); dirs.append([g, limpa(r[idr])])
wl["A1"] = "Gerada pelos scripts a partir das abas-base + CADASTROS. Não editar."
tabela(wl, "tPlacas", ["Placa","Tipo","Transportadora"], placas, c0=1, r0=2)
tabela(wl, "tTransp", ["Transportadora"], [[t] for t in transp], c0=5, r0=2)
tabela(wl, "tDiretores", ["Gerente","Diretor"], dirs, c0=7, r0=2)

# ---------- abas-base ----------
for aba in ["ESTRUTURA COMERCIAL","BASE ITENS","BASE VEÍCULOS"]:
    w = wb.create_sheet(aba); n = 0; manter = None
    for r in src[aba].iter_rows(values_only=True):
        r = [limpa(v) for v in r]
        if aba == "ESTRUTURA COMERCIAL":  # só o necessário: sem CPF, e-mail, telefone
            if manter is None: manter = [j for j, h in enumerate(r) if str(h or "").strip().upper() in ("NM_SUPERVISOR", "NM_TATICO", "DIRETOR", "GERENTE", "NEGOCIO")]
            r = [r[j] if j < len(r) else None for j in manter]
        if n and not any(v not in (None, "") for v in r): continue
        w.append(r); n += 1
    for c in w[1]: c.font = Font(bold=True, color="FFFFFF"); c.fill = PatternFill("solid", fgColor=NAVY)
    w.freeze_panes = "A2"
wb.save(saida); print("ok", saida)
