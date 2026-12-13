"""Monta os Office Scripts finais (planilha/scripts/*.ts) a partir de scripts-src, com colunas e fórmulas de definicoes.py."""
import os, sys, json
D = os.path.dirname(os.path.abspath(__file__)); sys.path.insert(0, D)
from definicoes import NOMES, COLS, formula
comum = open(os.path.join(D, "scripts-src", "comum.ts"), encoding="utf-8").read()
forms = {c: "=" + formula(c, "api") for c, t in COLS if t == "f"}
comum = comum.replace("__COLS__", json.dumps(NOMES, ensure_ascii=False)).replace("__FORMULAS__", json.dumps(forms, ensure_ascii=False, indent=1))
os.makedirs(os.path.join(D, "scripts"), exist_ok=True)
for src, nome in [("importar.ts", "Importar Ravex.ts"), ("historico.ts", "Atualizar historico.ts")]:
    corpo = open(os.path.join(D, "scripts-src", src), encoding="utf-8").read()
    i = corpo.index("function main(")
    txt = corpo[:i] + comum + "\n" + corpo[i:]   # main fica no fim
    txt = "/* Controle de Descargas — " + nome[:-3] + ". Copie TUDO e cole em Automatizar → Novo Script. Gerado por gerar_scripts.py. */\n" + txt
    open(os.path.join(D, "scripts", nome), "w", encoding="utf-8", newline="\r\n").write(txt)
    print("ok", nome, len(txt))
