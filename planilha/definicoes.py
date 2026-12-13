"""Definição única das colunas e fórmulas da planilha simples (usada pelo gerador e pelos scripts)."""
T = "tControle"
# (nome, tipo) — tipo: in = digitado/importado, f = fórmula, d = data
COLS = [
  ("Viagem","in"), ("Seq","in"), ("Cliente","in"), ("Operador","in"), ("Placa","in"), ("Tipo veículo","f"), ("Transportadora","in"),
  ("Chegada","d"), ("Saída","d"), ("Status","in"), ("Situação","f"), ("Tempo no cliente","f"), ("Obs","in"),
  ("Negócio resumo","in"), ("Gerente resumo","in"), ("Diretor","f"),
  ("Negócio do cliente","in"), ("Gerente do cliente","in"), ("Supervisor","in"),
  ("NF primeira","in"), ("NF última","in"), ("Qtd NFs","in"), ("Peso líquido","in"), ("Início real","d"),
  ("Alerta cadastro","f"), ("Horas no cliente","f"), ("Diárias","f"), ("Conta no resumo","f"), ("Dias","f"),
  ("Chave","in"), ("Item principal","in"), ("Atualizado em","d"),
]
NOMES = [c for c, _ in COLS]
HIST_EXTRA = ["Finalizada em", "Reabrir"]
STATUS = ["Em rota","Aguardando descarga","Descarregando","Retido","Devolução","Finalizada"]
DIR_FIXO = {"ALIM. PREP.": "Nelson Gabriel Fecher Junior", "IN NATURA": "Luiz Claudio Dias De Oliveira"}

# {Col} = célula desta linha
F = {
 "Tipo veículo": 'IF({Placa}="","",IFERROR(INDEX(tCadVeiculos[Tipo],MATCH({Placa},tCadVeiculos[Placa],0))&"",IFERROR(INDEX(tPlacas[Tipo],MATCH({Placa},tPlacas[Placa],0))&"","PLACA SEM CADASTRO")))',
 "Situação": 'IF(AND({Chegada}<>"",NOT(ISNUMBER({Chegada}))),"⚠ Chegada inválida",IF(AND({Saída}<>"",NOT(ISNUMBER({Saída}))),"⚠ Saída inválida",IF(AND({Saída}<>"",{Chegada}=""),"⚠ Saída sem chegada",IF(AND({Saída}<>"",{Saída}<{Chegada}),"⚠ Saída antes da chegada",IF(OR({Chegada}>NOW()+0.01,{Saída}>NOW()+0.01),"⚠ Horário futuro",IF({Saída}<>"","Entregue",IF({Chegada}<>"","Aguardando","A chegar")))))))',
 "Tempo no cliente": 'IF({Horas no cliente}="","",INT({Horas no cliente}/24)&"d "&INT(MOD({Horas no cliente},24))&"h"&RIGHT("0"&INT(MOD({Horas no cliente}*60,60)),2))',
 "Diretor": 'IFERROR(IF(INDEX(tNegocios[Diretor fixo],MATCH({Negócio resumo},tNegocios[Negócio],0))&""<>"",INDEX(tNegocios[Diretor fixo],MATCH({Negócio resumo},tNegocios[Negócio],0)),1/0),IFERROR(IF(INDEX(tCadGerentes[Diretor],MATCH({Gerente resumo},tCadGerentes[Gerente],0))&""<>"",INDEX(tCadGerentes[Diretor],MATCH({Gerente resumo},tCadGerentes[Gerente],0)),1/0),IFERROR(INDEX(tDiretores[Diretor],MATCH({Gerente resumo},tDiretores[Gerente],0))&"","SEM DIRETOR")))',
 "Alerta cadastro": 'TRIM(IF({Placa}="","Sem placa",IF(COUNTIF(tPlacas[Placa],{Placa})+COUNTIF(tCadVeiculos[Placa],{Placa})=0,"Placa sem cadastro",""))&" "&IF({Transportadora}="","Sem transportadora",IF(COUNTIF(tTransp[Transportadora],{Transportadora})+COUNTIF(tCadTransportadoras[Transportadora],{Transportadora})=0,"Transportadora sem cadastro","")))',
 "Horas no cliente": 'IF(AND(ISNUMBER({Chegada}),OR({Saída}="",AND(ISNUMBER({Saída}),{Saída}>={Chegada}))),(IF(ISNUMBER({Saída}),{Saída},NOW())-{Chegada})*24,"")',
 "Diárias": 'IF({Horas no cliente}="","",INT({Horas no cliente}/24))',
 "Conta no resumo": 'IF(AND(ISNUMBER({Chegada}),{Saída}=""),IF(COUNTIFS(tControle[Viagem],{Viagem},tControle[Saída],"",tControle[Chegada],"<"&{Chegada})+COUNTIFS(tControle[Viagem],{Viagem},tControle[Saída],"",tControle[Chegada],{Chegada},tControle[Seq],"<"&{Seq})=0,1,0),0)',
 "Dias": 'IF({Conta no resumo}=1,MIN(6,INT({Horas no cliente}/24)),"")',
}
def formula(col, modo):
    """modo 'arquivo' (xlsx) ou 'api' (Office Scripts)"""
    s = F[col]
    for c in NOMES:
        s = s.replace("{" + c + "}", f"{T}[[#This Row],[{c}]]" if modo == "arquivo" else f"[@[{c}]]")
    return s

DIAS = ["0 DIA","1 DIA","2 DIAS","3 DIAS","4 DIAS","5 DIAS","6+ DIAS"]
def f_resumo(tipo, linha, k, modo):
    """fórmulas do RESUMO. tipo: neg|dir|ger|tot; k: 0..6, 'tot', 'max'; células: A=negócio, B=nome"""
    filt = {"neg": f",{T}[Negócio resumo],$A{linha}", "dir": f",{T}[Negócio resumo],$A{linha},{T}[Diretor],$B{linha}",
            "ger": f",{T}[Negócio resumo],$A{linha},{T}[Gerente resumo],$B{linha}", "tot": ""}[tipo]
    if k == "tot": return f"=COUNTIFS({T}[Conta no resumo],1{filt})"
    if k == "max": return f"={'_xlfn.' if modo == 'arquivo' else ''}MAXIFS({T}[Horas no cliente],{T}[Conta no resumo],1{filt})"
    return f"=COUNTIFS({T}[Conta no resumo],1{filt},{T}[Dias],{k})"
def f_tempo(ref):
    return f'=IF(N({ref})=0,"",INT({ref}/24)&"d "&INT(MOD({ref},24))&"h"&RIGHT("0"&INT(MOD({ref}*60,60)),2))'
