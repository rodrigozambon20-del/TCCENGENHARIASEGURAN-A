# -*- coding: utf-8 -*-
"""
Gera Planilha_Dados_Fibra.xlsx (v2) para o levantamento de postes ocupados
por cabos de telecomunicações.

As colunas seguem a ficha por poste do documento "TCC SST: ocupação de postes
por cabos de telecom" (Claude Docs, 29/12/2026), na mesma ordem do cabeçalho
CSV de lá, e depois vêm as verificações calculadas. Os limites ficam na aba
Referencia e são editáveis: NBR 15214 (edição de 2005, exigida no contrato-modelo
e reproduzida nos memoriais aprovados), NR-10 (Anexo II, faixa de 10 a 15 kV — rede
de 11,9 kV) e critérios do próprio estudo.

Uso:  python3 gerar_planilha_fibra.py      Requer: pip install openpyxl
"""
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import FormulaRule
from openpyxl.utils import get_column_letter as L
get_column_letter = L

import os, sys
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from itens_f3 import ITENS_F3
OUT = os.path.join(os.path.dirname(os.path.abspath(__file__)), "Planilha_Dados_Fibra.xlsx")
HEAD = PatternFill("solid", fgColor="16233F")
INPUT = PatternFill("solid", fgColor="FFF8DC")
CALC = PatternFill("solid", fgColor="E8EEF6")
RED = PatternFill("solid", fgColor="F4C7C3")
AMBER = PatternFill("solid", fgColor="FCE8B2")
WHITE = Font(color="FFFFFF", bold=True)
thin = Side(style="thin", color="B8C2D0")
BOX = Border(left=thin, right=thin, top=thin, bottom=thin)
N = 200
LAST = N + 1

wb = Workbook()


def header(ws, cols, widths):
    for i, (c, w) in enumerate(zip(cols, widths), 1):
        cell = ws.cell(row=1, column=i, value=c)
        cell.fill = HEAD; cell.font = WHITE; cell.border = BOX
        cell.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")
        ws.column_dimensions[L(i)].width = w
    ws.row_dimensions[1].height = 60
    ws.freeze_panes = "B2"


def paint(ws, r1, r2, c1, c2, fill):
    for r in range(r1, r2 + 1):
        for c in range(c1, c2 + 1):
            cell = ws.cell(row=r, column=c)
            cell.fill = fill; cell.border = BOX


def listv(ws, options, rng):
    dv = DataValidation(type="list", formula1='"' + ",".join(options) + '"', allow_blank=True)
    ws.add_data_validation(dv); dv.add(rng)


# ------------------------------------------------------------ Leia-me -------
ws = wb.active; ws.title = "Leia-me"
ws.column_dimensions["A"].width = 115
for i, t in enumerate([
    "PLANILHA DE CAMPO — OCUPAÇÃO DE POSTES POR CABOS DE TELECOMUNICAÇÕES (v2)",
    "",
    "Células AMARELAS = você preenche. Células AZUIS = calculadas (não editar).",
    "Uma linha por poste. Código do sorteio: U-01 a U-30, R-01 a R-30; reservas UR-01…, RR-01….",
    "Amostra: 60 postes sorteados do cadastro (30 urbanos, 30 rurais) — ver Sorteio_60_Postes.xlsx. O total 'Geral' é ponderado pelo tamanho de cada estrato no cadastro.",
    "Tudo medido do chão: medidor laser de altura de cabos ou trena laser. Nunca tocar em cabo ou poste.",
    "",
    "Postes      — a ficha completa (mesmos campos e ordem do cabeçalho CSV do documento do TCC),",
    "              seguida das verificações automáticas (colunas azuis).",
    "Equipes     — observação de equipes de telecom em serviço, quando encontrar.",
    "Fotos       — registro fotográfico.",
    "Resumo      — percentuais com margem de erro (IC 95%), geral e por estrato.",
    "Referencia  — limites usados nas verificações. Ajuste se a NBR 15214 (2024), a GED 0270 da CPFL",
    "              ou uma norma da CERPRO trouxerem valores diferentes: tudo se recalcula.",
    "",
    "Anonimato: nomes de ocupantes, números operativos e coordenadas ficam só aqui; no TCC aparecem",
    "como Ocupante A, B… e por trecho.",
], 1):
    ws.cell(row=i, column=1, value=t)
ws["A1"].font = Font(bold=True, size=13, color="16233F")

# ---------------------------------------------------------- Referência -----
ref = wb.create_sheet("Referencia")
for c, w in zip("ABC", (52, 12, 70)):
    ref.column_dimensions[c].width = w
REF = [
    ("Parâmetro", "Valor", "Fonte / observação"),
    ("Altura mínima do cabo no vão — urbano, sobre rua (m)", 5.0,
     "NBR 15214 — ruas e avenidas, flecha máxima a 50 °C (memoriais aprovados pela CERPRO)"),
    ("Altura mínima do cabo no vão — rural, tráfego (m)", 4.5,
     "NBR 15214 — rural acessível a veículos / travessia de estrada particular (6,0 m onde há máquinas agrícolas)"),
    ("Altura mínima sobre calçada / via de pedestres (m)", 3.0,
     "NBR 15214 — ruas e vias exclusivas de pedestres"),
    ("Afastamento mínimo telecom → MT até 15 kV (m)", 1.5,
     "NBR 15214 (exigida no contrato-modelo de compartilhamento da CERPRO); mesmo valor dos "
     "memoriais de ocupantes aprovados pela CERPRO: 1.500 mm para 1 kV < U ≤ 15 kV"),
    ("Raio da zona controlada da NR-10, rede de 11,9 kV (m)", 1.38,
     "NR-10, Anexo II (Rc); zona de risco Rr = 0,38 m — norma regulamentadora, valor definitivo"),
    ("Afastamento mínimo telecom → BT (m)", 0.6,
     "NBR 15214 / memoriais aprovados pela CERPRO: 600 mm para U ≤ 1 kV"),
    ("Cabo ao alcance do público abaixo de (m)", 2.5, "Critério deste estudo, não de norma"),
    ("Postes ocupados no cadastro — estrato urbano", 539,
     "Cadastro dez/2026; núcleos compactos (ver Sorteio_60_Postes.xlsx, aba Método)"),
    ("Postes ocupados no cadastro — estrato rural", 961, "Cadastro dez/2026; demais postes"),
]
for i, row in enumerate(REF, 1):
    for j, v in enumerate(row, 1):
        c = ref.cell(row=i, column=j, value=v); c.border = BOX
        if i == 1:
            c.fill = HEAD; c.font = WHITE
for r in range(2, len(REF) + 1):
    ref.cell(row=r, column=2).fill = INPUT

# Matriz 5x5 do PGR da CERPRO (2026-2027, item 3.3, metodologia AIHA/Fundacentro).
# Linhas: probabilidade 5 (topo) a 1; colunas: severidade 1 a 5.
PGR = [["Tolerável", "Moderado", "Substancial", "Intolerável", "Intolerável"],   # P5
       ["Tolerável", "Tolerável", "Moderado", "Substancial", "Intolerável"],     # P4
       ["Trivial", "Tolerável", "Moderado", "Substancial", "Intolerável"],       # P3
       ["Trivial", "Tolerável", "Moderado", "Moderado", "Substancial"],          # P2
       ["Trivial", "Trivial", "Tolerável", "Moderado", "Moderado"]]              # P1
CORES = {"Trivial": "5BC8F5", "Tolerável": "92D050", "Moderado": "FFE699",
         "Substancial": "FFC000", "Intolerável": "E06666"}
M0 = len(REF) + 3
ref.cell(row=M0, column=1, value="Matriz de risco 5×5 do PGR da CERPRO (item 3.3) — "
         "probabilidade × severidade; a severidade pesa mais").font = Font(bold=True, color="16233F")
for j, h in enumerate(["Probabilidade \\ Severidade", "", "1 Leve", "2 Baixa", "3 Moderada",
                       "4 Alta", "5 Extrema"], 1):
    c = ref.cell(row=M0 + 1, column=j, value=h or None); c.fill = HEAD; c.font = WHITE
NOMES_P = {5: "5 Muito provável", 4: "4 Provável", 3: "3 Possível", 2: "2 Pouco provável", 1: "1 Rara"}
for i, linha in enumerate(PGR):
    p = 5 - i
    ref.cell(row=M0 + 2 + i, column=1, value=NOMES_P[p]).border = BOX
    for j, nivel in enumerate(linha):
        c = ref.cell(row=M0 + 2 + i, column=3 + j, value=nivel); c.border = BOX
        c.fill = PatternFill("solid", fgColor=CORES[nivel])
for col, w in zip("DEFG", (12, 12, 12, 12)):
    ref.column_dimensions[col].width = w
MATRIZ = f"Referencia!$C${M0 + 2}:$G${M0 + 6}"
ref.cell(row=M0 + 8, column=1, value=(
    "Severidade (PGR, AIHA): 1 lesão leve; 2 lesão/doença séria reversível; 3 crítica irreversível; "
    "4 incapacitante ou mortal; 5 mortes ou incapacidades múltiplas (> 10 pessoas). "
    "Probabilidade qualitativa (PGR): 1 controle excelente; 2 controle em conformidade legal; "
    "3 pequenas deficiências; 4 controle deficiente; 5 controle inexistente."))
ref.cell(row=M0 + 8, column=1).alignment = Alignment(wrap_text=True, vertical="top")
ref.merge_cells(start_row=M0 + 8, start_column=1, end_row=M0 + 8, end_column=7)
ref.row_dimensions[M0 + 8].height = 60
R_URB, R_RUR, R_CAL, R_MT, R_ZC, R_BT, R_ALC = (
    f"Referencia!$B${r}" for r in range(2, 9))

# ------------------------------------------------------------- Postes -------
ws = wb.create_sheet("Postes", 1)
FIELDS = [  # (cabeçalho, largura, tipo)  tipo: in = entrada, calc = fórmula
    ("codigo", 10, "in"), ("data_hora", 15, "in"), ("latitude", 11, "in"),
    ("longitude", 11, "in"), ("estrato", 9, "in"), ("trecho", 14, "in"),
    ("num_operativo", 11, "in"), ("detentora", 10, "in"), ("material_poste", 13, "in"),
    ("equipamento", 13, "in"), ("rede_mt", 10, "in"), ("rede_bt", 12, "in"),
    ("esquina_derivacao", 10, "in"), ("n_cabos_telecom", 9, "in"),
    ("n_pontos_ocupados", 9, "in"), ("n_com_plaqueta", 9, "in"),
    ("ocupantes_identificados", 18, "in"), ("n_sem_identificacao", 10, "in"),
    ("n_sem_uso", 9, "in"), ("feixe_acima_50mm", 9, "in"), ("reserva_tecnica", 13, "in"),
    ("n_caixas_no_poste", 9, "in"), ("ativo_no_poste", 9, "in"),
    ("altura_telecom_m", 10, "in"), ("altura_mt_m", 10, "in"),
    ("afast_telecom_mt_m", 10, "calc"), ("afast_telecom_bt_m", 10, "in"),
    ("altura_min_vao_m", 10, "in"), ("contato_rede", 9, "in"),
    ("fixacao_fora_faixa", 9, "in"), ("poste_danificado", 9, "in"),
    ("perigo_principal", 18, "in"), ("expostos", 16, "in"), ("severidade", 9, "in"),
    ("probabilidade", 9, "in"), ("nivel_risco", 8, "calc"),
    ("cabo_ao_alcance", 9, "in"), ("altura_min_calcada_m", 10, "in"),
    ("cabo_cruza_via", 9, "in"), ("uso_do_local", 16, "in"), ("movimento", 10, "in"),
    ("fotos", 10, "in"), ("observacoes", 28, "in"),
    # verificações
    ("✓ limite do vão (m)", 9, "calc"), ("✓ altura do vão", 9, "calc"),
    ("✓ afast. MT ≥ 1,5 m", 9, "calc"), ("✓ telecom dentro da zona controlada NR-10 (< 1,38 m)", 11, "calc"),
    ("✓ afast. BT ≥ 0,6 m", 9, "calc"), ("✓ altura sobre calçada", 9, "calc"),
    ("✓ telecom em poste com equipamento ou de esquina", 11, "calc"),
    ("✓ nº de não conformidades", 9, "calc"), ("✓ poste irregular", 9, "calc"),
    ("✓ classe de risco", 11, "calc"),
]
header(ws, [f[0] for f in FIELDS], [f[1] for f in FIELDS])
C = {name: L(i) for i, (name, _, _) in enumerate(FIELDS, 1)}
idx = {name: i for i, (name, _, _) in enumerate(FIELDS, 1)}

for r in range(2, LAST + 1):
    c = {k: f"{v}{r}" for k, v in C.items()}
    F = {
        "afast_telecom_mt_m": f'=IF(OR({c["altura_mt_m"]}="",{c["altura_telecom_m"]}=""),"",ROUND({c["altura_mt_m"]}-{c["altura_telecom_m"]},2))',
        "nivel_risco": f'=IF(OR({c["severidade"]}="",{c["probabilidade"]}=""),"",{c["severidade"]}*{c["probabilidade"]})',
        "✓ limite do vão (m)": f'=IF({c["estrato"]}="Urbano",{R_URB},IF({c["estrato"]}="Rural",{R_RUR},""))',
        "✓ altura do vão": f'=IF(OR({c["altura_min_vao_m"]}="",{C["✓ limite do vão (m)"]}{r}=""),"",IF({c["altura_min_vao_m"]}>={C["✓ limite do vão (m)"]}{r},"C","NC"))',
        "✓ afast. MT ≥ 1,5 m": f'=IF({c["afast_telecom_mt_m"]}="","",IF({c["afast_telecom_mt_m"]}>={R_MT},"C","NC"))',
        "✓ telecom dentro da zona controlada NR-10 (< 1,38 m)": f'=IF({c["afast_telecom_mt_m"]}="","",IF({c["afast_telecom_mt_m"]}<{R_ZC},"Sim","Não"))',
        "✓ afast. BT ≥ 0,6 m": f'=IF({c["afast_telecom_bt_m"]}="","",IF({c["afast_telecom_bt_m"]}>={R_BT},"C","NC"))',
        "✓ altura sobre calçada": f'=IF({c["altura_min_calcada_m"]}="","",IF({c["altura_min_calcada_m"]}>={R_CAL},"C","NC"))',
        "✓ telecom em poste com equipamento ou de esquina": (
            f'=IF({c["n_cabos_telecom"]}="","",IF(AND({c["n_cabos_telecom"]}>0,OR(AND({c["equipamento"]}<>"",'
            f'{c["equipamento"]}<>"Nenhum"),{c["esquina_derivacao"]}="Sim")),"NC","C"))'),
        "✓ nº de não conformidades": (
            f'=IF({c["n_cabos_telecom"]}="","",'
            f'({C["✓ altura do vão"]}{r}="NC")+({C["✓ afast. MT ≥ 1,5 m"]}{r}="NC")'
            f'+({C["✓ afast. BT ≥ 0,6 m"]}{r}="NC")+({C["✓ altura sobre calçada"]}{r}="NC")'
            f'+({C["✓ telecom em poste com equipamento ou de esquina"]}{r}="NC")'
            f'+(N({c["n_sem_identificacao"]})>0)+(N({c["n_sem_uso"]})>0)'
            f'+({c["feixe_acima_50mm"]}="Sim")+({c["reserva_tecnica"]}="Presa no poste")'
            f'+(N({c["n_caixas_no_poste"]})>0)+({c["ativo_no_poste"]}="Sim")'
            f'+({c["contato_rede"]}="Sim")+({c["fixacao_fora_faixa"]}="Sim")'
            f'+({c["cabo_ao_alcance"]}="Sim"))'),
        "✓ poste irregular": f'=IF({C["✓ nº de não conformidades"]}{r}="","",IF({C["✓ nº de não conformidades"]}{r}>0,"Sim","Não"))',
        "✓ classe de risco": (
            f'=IF(OR({c["severidade"]}="",{c["probabilidade"]}=""),"",'
            f'INDEX({MATRIZ},6-{c["probabilidade"]},{c["severidade"]}))'),
    }
    for name, formula in F.items():
        ws.cell(row=r, column=idx[name], value=formula)

for i, (name, _, kind) in enumerate(FIELDS, 1):
    paint(ws, 2, LAST, i, i, CALC if kind == "calc" else INPUT)


def rng(name):
    return f"{C[name]}2:{C[name]}{LAST}"


SIMNAO = ["Sim", "Não"]
listv(ws, ["Urbano", "Rural"], rng("estrato"))
listv(ws, ["CPFL", "CERPRO", "Outra"], rng("detentora"))
listv(ws, ["Concreto DT", "Concreto circular", "Madeira"], rng("material_poste"))
listv(ws, ["Nenhum", "Transformador", "Chave", "Religador", "Para-raios"], rng("equipamento"))
listv(ws, ["Nua", "Compacta", "Ausente"], rng("rede_mt"))
listv(ws, ["Multiplexada", "Nua", "Ausente"], rng("rede_bt"))
listv(ws, ["Ausente", "No vão", "Presa no poste"], rng("reserva_tecnica"))
listv(ws, ["Choque por aproximação da MT", "Queda de cabo na via", "Queda de altura", "Outro"],
      rng("perigo_principal"))
listv(ws, ["Eletricista da distribuidora", "Instalador de telecom", "Pedestre", "Motorista/motociclista"],
      rng("expostos"))
listv(ws, ["1", "2", "3", "4", "5"], rng("severidade"))
listv(ws, ["1", "2", "3", "4", "5"], rng("probabilidade"))
listv(ws, ["Escola", "Ponto de ônibus", "Comércio", "Residência", "Estrada rural"], rng("uso_do_local"))
listv(ws, ["Baixo", "Médio", "Alto"], rng("movimento"))
for k in ("esquina_derivacao", "feixe_acima_50mm", "ativo_no_poste", "contato_rede",
          "fixacao_fora_faixa", "poste_danificado", "cabo_ao_alcance", "cabo_cruza_via"):
    listv(ws, SIMNAO, rng(k))
for k in ("✓ altura do vão", "✓ afast. MT ≥ 1,5 m", "✓ afast. BT ≥ 0,6 m", "✓ altura sobre calçada",
          "✓ telecom em poste com equipamento ou de esquina"):
    col = C[k]
    ws.conditional_formatting.add(rng(k), FormulaRule(formula=[f'{col}2="NC"'], fill=RED))
for k in ("✓ telecom dentro da zona controlada NR-10 (< 1,38 m)", "✓ poste irregular"):
    col = C[k]
    ws.conditional_formatting.add(rng(k), FormulaRule(formula=[f'{col}2="Sim"'], fill=RED))
col = C["✓ classe de risco"]
ws.conditional_formatting.add(rng("✓ classe de risco"),
                              FormulaRule(formula=[f'OR({col}2="Substancial",{col}2="Intolerável")'], fill=RED))
ws.conditional_formatting.add(rng("✓ classe de risco"), FormulaRule(formula=[f'{col}2="Moderado"'], fill=AMBER))

# ------------------------------------------------------------- Equipes ------
eq = wb.create_sheet("Equipes")
items = [t for t, _ in ITENS_F3]
NI = len(items)
c1, cN = get_column_letter(6), get_column_letter(5 + NI)          # F … último item
header(eq, ["Data", "Trecho", "Ocupante (letra)", "Nº pessoas", "Atividade"] + items + ["Nº de NC", "Obs."],
       [11, 12, 9, 8, 18] + [13] * NI + [8, 30])
for r in range(2, 42):
    eq.cell(row=r, column=6 + NI, value=f'=IF(A{r}="","",COUNTIF({c1}{r}:{cN}{r},"NC"))')
paint(eq, 2, 41, 1, 5 + NI, INPUT); paint(eq, 2, 41, 7 + NI, 7 + NI, INPUT); paint(eq, 2, 41, 6 + NI, 6 + NI, CALC)
listv(eq, ["C", "NC", "NA"], f"{c1}2:{cN}41")
eq.conditional_formatting.add(f"{c1}2:{cN}41", FormulaRule(formula=[f'{c1}2="NC"'], fill=RED))
COL_F3 = {k: get_column_letter(6 + i) for i, (_, k) in enumerate(ITENS_F3)}

# --------------------------------------------------------------- Fotos ------
fo = wb.create_sheet("Fotos")
header(fo, ["Nº foto", "Poste", "Tipo (geral / topo / plaqueta / outra)", "O que mostra", "Desfocar?", "Arquivo"],
       [9, 10, 16, 50, 11, 28])
paint(fo, 2, 401, 1, 6, INPUT)
listv(fo, SIMNAO, "E2:E401")

# -------------------------------------------------------------- Resumo ------
rs = wb.create_sheet("Resumo", 2)
rs.column_dimensions["A"].width = 60
for cl in "BCD":
    rs.column_dimensions[cl].width = 14
for j, h in enumerate(["Indicador", "Geral", "Urbano", "Rural"], 1):
    cell = rs.cell(row=1, column=j, value=h); cell.fill = HEAD; cell.font = WHITE


def col(name):
    return f"Postes!${C[name]}$2:${C[name]}${LAST}"


EST = col("estrato")


def cnt(name, crit, estr=None):
    if estr is None:
        return f'COUNTIFS({col(name)},"{crit}",{EST},"<>")'
    return f'COUNTIFS({col(name)},"{crit}",{EST},"{estr}")'


def npost(estr=None):
    if estr is None:
        return f'COUNTIFS({col("n_cabos_telecom")},"<>",{EST},"<>")'
    return f'COUNTIFS({col("n_cabos_telecom")},"<>",{EST},"{estr}")'


def pct(name, bad, good, estr):
    b = cnt(name, bad, estr); g = cnt(name, good, estr)
    return f'=IFERROR({b}/({b}+{g}),"")'


rows = []
rows.append(("Postes levantados", [f"={npost(e)}" for e in (None, "Urbano", "Rural")], None))
rows.append(("% de postes irregulares (ao menos 1 não conformidade)",
             [pct("✓ poste irregular", "Sim", "Não", e) for e in (None, "Urbano", "Rural")], "pct"))
rows.append(("  margem de erro (IC 95%, ± pontos percentuais)", "MARGEM", "pct"))
rows.append(("Média de cabos de telecom por poste",
             [f'=IFERROR(ROUND(AVERAGEIFS({col("n_cabos_telecom")},{EST},"{e}"),1),"")' if e else
              f'=IFERROR(ROUND(AVERAGE({col("n_cabos_telecom")}),1),"")' for e in (None, "Urbano", "Rural")], None))
rows.append(("Máximo de cabos em um poste",
             [f'=IFERROR(_xlfn.MAXIFS({col("n_cabos_telecom")},{EST},"{e}"),"")' if e else
              f'=IFERROR(MAX({col("n_cabos_telecom")}),"")' for e in (None, "Urbano", "Rural")], None))
for lab, name, bad, good in [
    ("% vãos abaixo da altura mínima", "✓ altura do vão", "NC", "C"),
    ("% afastamento telecom–MT abaixo de 1,5 m", "✓ afast. MT ≥ 1,5 m", "NC", "C"),
    ("% telecom dentro da zona controlada da NR-10 (< 1,38 m)",
     "✓ telecom dentro da zona controlada NR-10 (< 1,38 m)", "Sim", "Não"),
    ("% afastamento telecom–BT abaixo de 0,6 m", "✓ afast. BT ≥ 0,6 m", "NC", "C"),
    ("% calçadas com cabo abaixo de 3,0 m", "✓ altura sobre calçada", "NC", "C"),
    ("% telecom em poste com equipamento ou de esquina",
     "✓ telecom em poste com equipamento ou de esquina", "NC", "C"),
]:
    rows.append((lab, [pct(name, bad, good, e) for e in (None, "Urbano", "Rural")], "pct"))
for lab, name, crit in [
    ("% postes com cabo sem identificação", "n_sem_identificacao", ">0"),
    ("% postes com cabo aparentemente sem uso", "n_sem_uso", ">0"),
    ("% postes com caixa de emenda/terminação no poste", "n_caixas_no_poste", ">0"),
    ("% postes com sobra (reserva técnica) presa no poste", "reserva_tecnica", "Presa no poste"),
    ("% postes com feixe acima de 50 mm", "feixe_acima_50mm", "Sim"),
    ("% postes com equipamento ativo no poste", "ativo_no_poste", "Sim"),
    ("% postes com cabo em contato com a rede/estrutura", "contato_rede", "Sim"),
    ("% postes com fixação fora da faixa de telecom", "fixacao_fora_faixa", "Sim"),
    ("% postes com cabo ao alcance do público (< 2,5 m)", "cabo_ao_alcance", "Sim"),
    ("% postes danificados, inclinados ou sobrecarregados", "poste_danificado", "Sim"),
]:
    rows.append((lab, [f'=IFERROR({cnt(name, crit, e)}/{npost(e)},"")' for e in (None, "Urbano", "Rural")], "pct"))
for classe in ("Trivial", "Tolerável", "Moderado", "Substancial", "Intolerável"):
    rows.append((f"Postes com risco {classe.lower()}",
                 [f"={cnt('✓ classe de risco', classe, e)}" for e in (None, "Urbano", "Rural")], None))
rows.append(("Equipes de telecom observadas", ['=COUNTA(Equipes!A2:A41)', "", ""], None))
for lab, k in [("  sem isolamento da área para pedestres", "isolamento"),
               ("  sem sinalização para veículos", "sinalizacao"),
               ("  escada apoiada nos cabos ou na cordoalha", "escada_cabos"),
               ("  escada sem amarração ou estabilização", "amarracao"),
               ("  sem pessoa no solo", "ajudante"),
               ("  sem talabarte ancorado no poste", "talabarte"),
               ("  perto da rede elétrica", "distancia"),
               ("  cabo lançado por cima ou por entre a rede", "lancamento")]:
    rows.append((lab, [f'=COUNTIF(Equipes!{COL_F3[k]}2:{COL_F3[k]}41,"NC")', "", ""], None))

NU = f"Referencia!$B${len(REF) - 1}"
NR = f"Referencia!$B${len(REF)}"
WU, WR = f"({NU}/({NU}+{NR}))", f"({NR}/({NU}+{NR}))"
r = 2
for lab, vals, fmt in rows:
    rs.cell(row=r, column=1, value=lab)
    if vals == "MARGEM":
        for j in range(3):
            colL = "BCD"[j]
            f = f'=IFERROR(1.96*SQRT({colL}{r-1}*(1-{colL}{r-1})/{colL}{r-2}*(1-{colL}{r-2}/{NU if j == 1 else NR})),"")'
            if j == 0:   # total ponderado: variância estratificada
                f = (f'=IFERROR(1.96*SQRT({WU}^2*C{r-1}*(1-C{r-1})/C{r-2}*(1-C{r-2}/{NU})'
                     f'+{WR}^2*D{r-1}*(1-D{r-1})/D{r-2}*(1-D{r-2}/{NR})),"")')
            cell = rs.cell(row=r, column=2 + j, value=f)
            cell.fill = CALC; cell.border = BOX; cell.number_format = "0.0%"
    else:
        if fmt == "pct":   # Geral = média ponderada dos estratos
            vals = [f'=IFERROR({WU}*C{r}+{WR}*D{r},"")'] + list(vals[1:])
        for j, v in enumerate(vals):
            if v == "":
                continue
            cell = rs.cell(row=r, column=2 + j, value=v)
            cell.fill = CALC; cell.border = BOX
            if fmt == "pct":
                cell.number_format = "0.0%"
    r += 1

wb.save(OUT)
print(f"OK: {OUT} — {len(FIELDS)} colunas na aba Postes")
