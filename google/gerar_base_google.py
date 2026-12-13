"""Gera a planilha inicial do web app Google: só as abas-base, com as colunas que o app usa (sem CPF/e-mail/telefone).
Uso: python google/gerar_base_google.py <referencia.xlsx> <saida.xlsx>"""
import sys, openpyxl
from openpyxl.styles import Font, PatternFill
src = openpyxl.load_workbook(sys.argv[1], read_only=True, data_only=True)
MANTER = {"ESTRUTURA COMERCIAL": ["NM_SUPERVISOR", "NM_TATICO", "GERENTE", "DIRETOR", "NEGOCIO"],
          "BASE ITENS": ["Cd Item", "Nm Item", "NEGOCIO AGRUP"],
          "BASE VEÍCULOS": ["PLACA", "TIPOVEÍCULO", "TRANSPORTADOR"]}
limpa = lambda v: v.replace("\xa0", " ").strip() if isinstance(v, str) else v
wb = openpyxl.Workbook(); wb.remove(wb.active)
for aba, cols in MANTER.items():
    rows = list(src[aba].iter_rows(values_only=True)); h = [str(x or "").strip().upper() for x in rows[0]]
    js = [h.index(c.upper()) for c in cols]
    w = wb.create_sheet(aba); w.append(cols)
    for r in rows[1:]:
        l = [limpa(r[j]) if j < len(r) else None for j in js]
        if any(v not in (None, "") for v in l): w.append(l)
    for c in w[1]: c.font = Font(bold=True, color="FFFFFF"); c.fill = PatternFill("solid", fgColor="1B2952")
    w.freeze_panes = "A2"; print(aba, w.max_row - 1, "linhas")
wb.save(sys.argv[2])
