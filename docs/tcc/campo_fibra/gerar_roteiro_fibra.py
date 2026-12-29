# -*- coding: utf-8 -*-
"""
Gera Roteiro_Campo_Fibra.docx: roteiro de campo do estudo de caso
"ocupação de postes da rede de distribuição por cabos de telecomunicações".

Uso:  python3 gerar_roteiro_fibra.py      Requer: pip install python-docx

Valores de referência (conferir no texto oficial antes da redação final):
ABNT NBR 15214:2005 conforme reproduzida em normas de distribuidoras —
5,00 m (ruas e avenidas), 4,50 m (entradas de prédios / uso restrito a
veículos), 6,00 a 7,00 m (rodovias/ferrovias, varia por fonte), 600 mm entre
telecom e neutro, caixa de emenda/reserva técnica no vão a ≥ 2 m do poste,
diâmetro ≤ 65 mm por ponto de fixação, faixa de ocupação de 500 mm.
"""
from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

import os
OUT = os.path.join(os.path.dirname(os.path.abspath(__file__)), "Roteiro_Campo_Fibra.docx")
NAVY = RGBColor(0x16, 0x23, 0x3F)

doc = Document()
st = doc.styles["Normal"]
st.font.name = "Arial"; st.font.size = Pt(10.5)
st.element.rPr.rFonts.set(qn("w:eastAsia"), "Arial")
st.paragraph_format.space_after = Pt(4)
for name, size in (("Heading 1", 15), ("Heading 2", 12.5), ("Heading 3", 11)):
    h = doc.styles[name]
    h.font.name = "Arial"; h.font.size = Pt(size); h.font.bold = True
    h.font.color.rgb = NAVY
    h.element.rPr.rFonts.set(qn("w:eastAsia"), "Arial")
    h.paragraph_format.space_before = Pt(10); h.paragraph_format.space_after = Pt(4)
for sec in doc.sections:
    sec.page_width, sec.page_height = Cm(21), Cm(29.7)
    sec.top_margin = sec.bottom_margin = Cm(1.6)
    sec.left_margin = sec.right_margin = Cm(1.8)

fp = doc.sections[0].footer.paragraphs[0]
fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
r = fp.add_run("Roteiro de campo — cabos de telecom em postes · pág. "); r.font.size = Pt(8)
run = fp.add_run(); run.font.size = Pt(8)
for el, attrs, text in (("w:fldChar", {"w:fldCharType": "begin"}, None),
                        ("w:instrText", {"xml:space": "preserve"}, "PAGE"),
                        ("w:fldChar", {"w:fldCharType": "end"}, None)):
    n = OxmlElement(el)
    for k, v in attrs.items():
        n.set(qn(k), v)
    if text:
        n.text = text
    run._r.append(n)


def _runs(par, text, size=None, italic=False, bold=False):
    for i, chunk in enumerate(text.split("**")):
        if chunk:
            rr = par.add_run(chunk)
            rr.bold = bold or (i % 2 == 1); rr.italic = italic
            if size:
                rr.font.size = Pt(size)


def p(text, bold=False, size=None, italic=False, align=None, after=None):
    par = doc.add_paragraph()
    _runs(par, text, size, italic, bold)
    if align:
        par.alignment = align
    if after is not None:
        par.paragraph_format.space_after = Pt(after)
    return par


def bullets(items, style="List Bullet"):
    for it in items:
        _runs(doc.add_paragraph(style=style), it)


def shade(cell, hex_color):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear"); shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), hex_color)
    tcPr.append(shd)


def fix_widths(t, widths):
    t.autofit = False
    layout = OxmlElement("w:tblLayout"); layout.set(qn("w:type"), "fixed")
    t._tbl.tblPr.append(layout)
    for gc, w in zip(t._tbl.tblGrid.findall(qn("w:gridCol")), widths):
        gc.set(qn("w:w"), str(int(Cm(w).twips)))
    for i, w in enumerate(widths):
        t.columns[i].width = Cm(w)
    for row in t.rows:
        for i, w in enumerate(widths):
            row.cells[i].width = Cm(w)


def spacer():
    sp = doc.add_paragraph(); sp.paragraph_format.space_after = Pt(0)
    sp.add_run().font.size = Pt(4)


def table(header, rows, widths, font=9, blank_rows=0, row_height=None):
    t = doc.add_table(rows=1, cols=len(header))
    t.style = "Table Grid"; t.alignment = WD_TABLE_ALIGNMENT.CENTER
    for i, h in enumerate(header):
        c = t.rows[0].cells[i]; c.text = ""
        rr = c.paragraphs[0].add_run(h); rr.bold = True; rr.font.size = Pt(font)
        shade(c, "DCE3EE")
    for row in list(rows) + [[""] * len(header) for _ in range(blank_rows)]:
        cells = t.add_row().cells
        for i, val in enumerate(row):
            cells[i].text = ""
            _runs(cells[i].paragraphs[0], str(val), size=font)
    fix_widths(t, widths)
    if row_height:
        for row in t.rows[1:]:
            row.height = Cm(row_height)
    spacer()
    return t


def field_lines(labels, width=17.4):
    t = doc.add_table(rows=0, cols=2); t.style = "Table Grid"
    for lab in labels:
        cells = t.add_row().cells
        cells[0].text = ""
        rr = cells[0].paragraphs[0].add_run(lab); rr.font.size = Pt(9); rr.bold = True
        shade(cells[0], "F2F4F7")
        t.rows[-1].height = Cm(0.66)
    fix_widths(t, [6.2, width - 6.2])
    spacer()


def page_break():
    doc.add_paragraph().add_run().add_break(WD_BREAK.PAGE)


SN = "S / N"

# ============================================================== CAPA =========
p("ROTEIRO DE CAMPO", bold=True, size=20, align=WD_ALIGN_PARAGRAPH.CENTER, after=0)
p("Estudo de caso: ocupação de postes da rede de distribuição por cabos de "
  "telecomunicações", bold=True, size=13, align=WD_ALIGN_PARAGRAPH.CENTER, after=2)
p("Monografia — Especialização em Engenharia de Segurança do Trabalho "
  "(PECE/EPUSP) — Rodrigo Zambon — tema registrado pela supervisão",
  size=9.5, italic=True, align=WD_ALIGN_PARAGRAPH.CENTER, after=10)

doc.add_heading("Como usar este roteiro", level=2)
bullets([
    "Leia as seções 1 a 3 antes do campo. **Imprima as fichas** (seção 4): a "
    "**F1** uma por dia de campo, a **F2** uma por poste (ou use a "
    "planilha direto no celular), a **F3** sempre que encontrar uma equipe "
    "trabalhando no poste, a **F4** uma por eletricista entrevistado, a **F5** "
    "acompanha todo o estudo.",
    "**Códigos:** os do sorteio (U-01 a U-30 urbanos, R-01 a R-30 rurais; "
    "reservas UR-01…, RR-01…); eletricistas por E1, E2…; ocupantes "
    "por letra (Ocupante A, B…) no TCC. Nomes, números operativos e "
    "coordenadas ficam só nos seus dados.",
    "Lance os dados em **Planilha_Dados_Fibra.xlsx** (mesma pasta): ela "
    "compara cada medição com o limite da norma e faz os totais.",
    "Antes do primeiro dia, peça a autorização do **Anexo A**.",
])

doc.add_heading("O que o estudo vai mostrar", level=2)
table(["Grupo exposto", "Risco", "O que você vai levantar", "Ficha"],
      [["Eletricistas da distribuidora", "Subida, posicionamento e ancoragem "
        "em poste congestionado; cabos de telecom no caminho; contato "
        "indireto com a rede (NR-10, NR-35)",
        "Nº de cabos e pontos de fixação por poste, equipamentos e sobras no "
        "poste, obstrução da subida; entrevista com eletricistas", "F2, F4"],
       ["Instaladores de telecom", "Choque elétrico perto da rede energizada; "
        "escada apoiada nos cabos no meio da via; falta de sinalização viária",
        "Afastamento telecom–rede elétrica; observação de equipes em serviço",
        "F2, F3"],
       ["População (motociclistas, veículos)", "Cabo baixo, solto ou caído "
        "na via", "Altura do cabo ao solo no meio do vão; cabos soltos, "
        "caídos ou abandonados", "F2"]],
      [3.6, 5.4, 6.2, 2.2])

doc.add_heading("Regras de segurança para você", level=2)
bullets([
    "**Tudo é medido do chão.** Não suba em poste, escada ou veículo para medir.",
    "**Nunca use trena metálica, vara ou haste perto da rede elétrica**, nem "
    "encoste em cabo de telecom: ele pode estar energizado por contato com a rede.",
    "**Cabo caído no chão: não toque.** Isole com distância, fotografe de "
    "longe e avise a distribuidora (risco grave e iminente).",
    "Fique na calçada; use **colete refletivo**; atenção ao trânsito ao "
    "medir no meio da rua; prefira horários de pouco movimento e luz do dia.",
    "Ao observar equipes de telecom, **não interfira** e não se aproxime da "
    "área de trabalho. Fotografe sem rostos e sem logotipos.",
])

page_break()

# ============================================================ 1 PREPARAÇÃO ==
doc.add_heading("1  Antes do campo — preparação", level=1)
table(["#", "Tarefa", "Quando", "Feito"],
      [["1", "Autorização por escrito da distribuidora para o levantamento e "
             "uso de informações (Anexo A)", "antes da 1ª saída", "☐"],
       ["2", "Pedir à distribuidora (anonimizado): norma técnica própria de "
             "compartilhamento de postes, nº de empresas ocupantes, "
             "notificações de irregularidade, registros de ocorrências "
             "envolvendo cabos de telecom", "antes da 1ª saída", "☐"],
       ["3", "Conseguir o instrumento de medição de altura (ver 1.1)", "antes da 1ª saída", "☐"],
       ["4", "Imprimir/baixar no celular a lista do sorteio (Sorteio_60_Postes.xlsx) e o mapa (ver 1.2)", "antes da 1ª saída", "☐"],
       ["5", "Imprimir fichas; colete refletivo, prancheta, trena comum "
             "(para distâncias no chão), celular carregado com GPS", "véspera", "☐"],
       ["6", "Piloto: 5 postes FORA da lista sorteada (ex.: reservas não usadas ou postes vizinhos), marcando o tempo de cada ficha", "até 02/01/2027", "☐"],
       ["7", "Agendar 4 a 6 entrevistas com eletricistas (F4)", "janeiro", "☐"]],
      [0.8, 11.6, 3.4, 1.4])

doc.add_heading("1.1  Como medir a altura dos cabos do chão", level=2)
table(["Opção", "Como funciona", "Observação"],
      [["**Medidor ultrassônico de altura de cabos** (recomendado)",
        "Aparelho de mão apontado para cima, embaixo do vão; mede a altura de "
        "vários cabos de uma vez", "Feito para isso; alugável ou emprestado "
        "por empresas de telecom/eletricidade. Anotar modelo e precisão."],
       ["**Trena a laser + método do ângulo**",
        "Mede a distância horizontal até a base do poste ou um ponto sob o "
        "cabo e o ângulo de visada (app de inclinômetro); altura = distância "
        "× tangente(ângulo) + altura dos olhos", "Mais barato; erro maior "
        "(registrar). A planilha calcula se você lançar distância e ângulo."],
       ["**Referência na foto**", "Foto com referência de altura conhecida "
        "(ex.: placa de rua padrão, porta)", "Só para casos extremos "
        "(cabo visivelmente baixo); anotar “estimado”."]],
      [4.2, 7.2, 6.0])
p("**Onde medir:** a altura que conta é a do **ponto mais baixo do cabo**, "
  "normalmente o **meio do vão** entre dois postes, não junto ao poste. Anote "
  "também a temperatura do ar: a norma considera a flecha máxima (cabo "
  "aquecido); medir em dia fresco **favorece** o cabo, então uma não "
  "conformidade encontrada é conservadora.", size=9.5)

doc.add_heading("1.2  Amostra", level=2)
bullets([
    "**60 postes já sorteados do cadastro de 1.500 postes ocupados** "
    "(arquivo Sorteio_60_Postes.xlsx, com link do mapa de cada poste): 30 no "
    "estrato urbano (539 postes em 8 núcleos compactos) e 50 no rural (961 postes "
    "ao longo das estradas). Margem (IC 95%): cerca de ±17 pontos em cada "
    "estrato e ±13 no total ponderado. Cerca de 3 a 4 manhãs de campo.",
    "Siga a **ordem da rota** da lista. **Não troque poste por outro “mais "
    "interessante”.** Só substitua se o poste não existir, não tiver cabo de "
    "telecom, estiver inacessível ou inseguro: anote o motivo e use a próxima "
    "reserva do mesmo estrato, na ordem.",
    "O piloto de 5 postes mostra o tempo por ficha e define quantos dias de "
    "campo cada estrato precisa.",
])

doc.add_heading("1.3  Base normativa (o que vale na rede da CERPRO)", level=2)
p("**Segurança do trabalho — Normas Regulamentadoras (valem para todos):**", size=9.5)
table(["Norma", "O que exige", "Onde entra no estudo"],
      [["NR-10 (2004, vigente até 31/05/2027)", "Zona de risco 0,38 m e zona controlada 1,38 m na faixa de 10 a 15 kV, que inclui a rede de 11,9 kV (Anexo II); "
        "zona controlada só para trabalhador autorizado; não eletricista na zona livre com instrução (10.8.9)",
        "Afastamento telecom–MT comparado com 1,38 m; risco do instalador de telecom"],
       ["Nova NR-10 (Portaria MTE 737/2026, vigência 01/06/2027)", "Trabalho em proximidade com compartilhamento "
        "de infraestrutura do SEP só por autorizado (10.14.1); análise de risco e instrução (10.14.1.2)",
        "Marco que vem aí: discussão e recomendações"],
       ["NR-35 (Portaria MTP 4.218/2022)", "Trabalho acima de 2 m: análise de risco com risco elétrico, "
        "permissão de trabalho, capacitação e autorização", "Eletricista e instalador que sobem no poste"],
       ["NR-1 (GRO/PGR)", "Inventário de riscos e plano de ação; matriz 5×5 do PGR da CERPRO "
        "(AIHA/Fundacentro: Trivial a Intolerável)",
        "Classificação de risco por poste com a mesma matriz do PGR; proposta de revisão do inventário"]],
      [4.6, 7.6, 5.2])
p("**Ocupação do poste — regulação e normas técnicas** (as NRs não fixam altura de "
  "cabo nem afastamento entre redes; isso vem daqui):", size=9.5)
table(["Fonte", "Situação", "Uso no estudo"],
      [["Norma técnica de compartilhamento e contrato-modelo da CERPRO (2021)", "Norma própria: até 5 pontos na faixa, só com projeto e contrato; o contrato exige a NBR 15214, "
        "plaqueta de identificação, adequação em 30 dias e em 24 h quando houver risco ao sistema",
        "Critérios de conformidade e prazos para a discussão"],
       ["ABNT NBR 15214", "Telecom–MT 1,5 m; telecom–BT 0,6 m; altura ao solo (flecha máx. 50 °C): ruas 5,0 m, "
        "entradas de prédios 4,5 m, vias de pedestres 3,0 m, rural com veículos 4,5 m, rural com "
        "máquinas agrícolas 6,0 m (edição 2005, exigida no contrato; iguais aos memoriais aprovados)",
        "Base das medições de afastamento e altura"],
       ["Res. Conjunta ANEEL/Anatel nº 4/2014 e REN ANEEL nº 1.044/2022", "Vigentes",
        "1 ponto por prestadora por poste; identificação; risco corrigido de imediato; ocupação clandestina"],
       ["Lei nº 15.570/2026", "Vigência em junho/2027", "Marco que vem aí"],
       ["Cemig ND-6.6 / CPFL GED 0270", "Normas de outras distribuidoras",
        "Só comparação"]],
      [5.2, 6.2, 6.0])
p("Na planilha (aba Referencia): 1,5 m telecom–MT e 0,6 m telecom–BT (NBR 15214) e 1,38 m (NR-10) "
  "e as alturas 5,0 m (rua), 4,5 m (rural) e 3,0 m (pedestres) vêm da NBR 15214.",
  italic=True, size=9)

doc.add_heading("1.4  Agenda", level=2)
table(["Período", "O quê"],
      [["até 02/01/2027", "Piloto de 5 postes; ajustar a ficha"],
       ["05 a 16/01/2027", "Campo: 60 postes (30 urbanos, 30 rurais); entrevistas (F4); equipes (F3)"],
       ["janeiro", "Introdução e revisão normativa em paralelo; levantamento de acidentes com a população"],
       ["até 12/02/2027", "Texto completo para a Profa. Renata"],
       ["até 22/02/2027", "Entrega da monografia em PDF no Moodle (Aviso da Turma 2025)"]],
      [4.5, 12.9])

page_break()

# ============================================================ 2 PROTOCOLO ===
doc.add_heading("2  Protocolo por poste (passo a passo)", level=1)
for s in [
    "Use o código do sorteio (U-01…), anote data/hora e o ponto de GPS do celular; "
    "anote o número operativo e a detentora (plaqueta do poste).",
    "Identifique o **poste** (material, equipamento: transformador, chave, "
    "religador, para-raios; esquina/derivação) e a **rede** (MT 11,9 kV nua "
    "ou compacta; BT multiplexada, nua ou ausente).",
    "**Conte:** cabos de telecom, pontos de fixação, cabos com plaqueta "
    "legível (e quais ocupantes), cabos sem identificação, cabos "
    "aparentemente sem uso; estime se o feixe passa de 50 mm.",
    "Veja **sobras e caixas:** reserva técnica (ausente, no vão ou presa no "
    "poste), caixas de emenda/terminação no poste, equipamento ativo no poste.",
    "**Meça do chão:** altura do cabo de telecom mais alto e do condutor de "
    "MT mais baixo, no poste (a planilha calcula o afastamento); afastamento "
    "telecom–BT; menor altura do cabo no vão sobre a via e sobre a calçada.",
    "**Condição:** cabo em contato com a rede/estrutura, fixação fora da "
    "faixa de telecom, poste inclinado/trincado/sobrecarregado; cabo ao "
    "alcance do público (abaixo de 2,5 m); cabo cruzando a via.",
    "**Risco:** perigo principal, quem fica exposto, severidade e "
    "probabilidade (1 a 5, pela matriz do PGR); uso do local e movimento.",
    "Fotografe: geral, topo do poste, plaqueta (F5).",
]:
    _runs(doc.add_paragraph(style="List Number"), s)
p("Tempo estimado: 5 a 8 minutos por poste — cerca de 15 a 20 postes por "
  "manhã.", italic=True, size=9.5)

doc.add_heading("2.1  Como os resultados serão apresentados (a planilha calcula)", level=2)
bullets([
    "% de postes com **pelo menos uma** não conformidade, com margem de erro "
    "(IC 95%), no total e por estrato (urbano × rural);",
    "% de vãos e calçadas com cabo **abaixo da altura mínima**;",
    "% de postes com afastamento telecom–MT **abaixo de 1,5 m** e com telecom "
    "**dentro da zona controlada da NR-10** (< 1,38 m);",
    "frequência de cada irregularidade (sem identificação, sem uso, sobra e "
    "caixa no poste, feixe > 50 mm, poste com equipamento ou de esquina…);",
    "distribuição dos postes por classe de risco (baixo a muito alto).",
])

page_break()

# ============================================================== FICHAS =====
doc.add_heading("Fichas de campo", level=1)
doc.add_heading("F1 — Identificação do dia de campo", level=2)
field_lines(["Trecho (código T1, T2…)", "Data / horário de início e fim",
             "Tipo (centro, residencial, travessia, rural/estrada)",
             "Temperatura do ar e tempo (sol, nublado, vento)",
             "Instrumento de altura: tipo, modelo, precisão",
             "Postes levantados (do código … ao código …)",
             "Observações gerais do dia"])

page_break()
doc.add_heading("F2 — Poste (uma por poste; mesmos campos da planilha)", level=2)
field_lines(["Código / data e hora / GPS anotado?",
             "Estrato (urbano/rural) e núcleo",
             "Nº operativo / detentora (CPFL, CERPRO, outra)",
             "Material (concreto DT / circular / madeira)",
             "Equipamento (nenhum / trafo / chave / religador / para-raios)",
             "Rede MT (nua/compacta) · BT (multiplexada/nua/ausente)",
             "Esquina ou derivação? (S/N)",
             "Nº de cabos de telecom · nº de pontos ocupados",
             "Nº com plaqueta legível · ocupantes identificados",
             "Nº sem identificação · nº aparentemente sem uso",
             "Feixe acima de 50 mm? (S/N)",
             "Reserva técnica (ausente / no vão / presa no poste)",
             "Nº de caixas no poste · equipamento ativo no poste? (S/N)",
             "Altura do telecom mais alto no poste (m)",
             "Altura do condutor de MT mais baixo no poste (m)",
             "Afastamento telecom–BT (m)",
             "Menor altura do cabo no vão sobre a via (m)",
             "Menor altura sobre a calçada (m)",
             "Cabo em contato com a rede/estrutura? (S/N; onde)",
             "Fixação fora da faixa de telecom? (S/N)",
             "Poste inclinado/trincado/sobrecarregado? (S/N)",
             "Cabo ao alcance do público (< 2,5 m)? · cruza a via? (S/N)",
             "Uso do local · movimento (baixo/médio/alto)",
             "Perigo principal · quem fica exposto",
             "Severidade (1–5) · probabilidade (1–5)",
             "Nº das fotos (geral / topo / plaqueta)",
             "Observações"])

page_break()
doc.add_heading("F3 — Observação de equipe de telecom em serviço", level=2)
p("Preencha só quando encontrar uma equipe trabalhando. Observe de longe; não "
  "interfira; fotos sem rosto e sem logotipo.", size=9.5)
field_lines(["Data / horário / trecho (código)", "Provedor (letra A, B…) / nº de pessoas",
             "Atividade (instalação, manutenção, retirada de cabo)"])
table(["#", "Item observado", "Resultado", "Obs."],
      [["1", "Sinalização viária (cones, placas, isolamento) quando a escada/veículo ocupa a via", "C / NC / NA", ""],
       ["2", "Escada apoiada no POSTE (não nos cabos) e amarrada/estabilizada", "C / NC / NA", ""],
       ["3", "Escada de material isolante (fibra), sem partes metálicas", "C / NC / NA", ""],
       ["4", "Trabalhador conectado (cinturão + talabarte) acima de 2 m", "C / NC / NA", ""],
       ["5", "Pessoa no solo apoiando a escada / controlando o trânsito", "C / NC / NA", ""],
       ["6", "Trabalhador mantendo distância da rede elétrica (fora da faixa da rede)", "C / NC / NA", ""],
       ["7", "Capacete com jugular, luvas, calçado de segurança", "C / NC / NA", ""],
       ["8", "Trabalho suspenso em chuva/vento", "C / NC / NA", ""],
       ["9", "Cabo novo instalado dentro da faixa de ocupação e com plaqueta", "C / NC / NA", ""]],
      [0.8, 11.2, 2.4, 3.0], font=8.5)

doc.add_heading("F4 — Conversa com eletricista da distribuidora (anônima, voluntária)", level=2)
p("Código: ______   Data: ____/____/______   Tempo na função: ______", size=9.5)
qs = ["Os cabos de telecom atrapalham a subida e o posicionamento no poste? Como?",
      "Onde você apoia a escada / ancora o talabarte quando o poste está cheio de cabos?",
      "Já passou por situação de risco por causa desses cabos (choque, queda, "
      "quase acidente, cabo enroscando)? Conte sem nomes.",
      "Já encontrou cabo de telecom encostando na rede ou energizado?",
      "Já viu instalador de telecom em situação perigosa (escada nos cabos, sem "
      "sinalização, perto da rede)?",
      "Já atendeu ocorrência com cabo caído/baixo atingindo pessoa ou veículo?",
      "Quanto tempo a mais leva um serviço em poste congestionado?",
      "O que a empresa poderia fazer para reduzir esse risco?"]
for i, q in enumerate(qs, 1):
    p(f"{i}. {q}", size=9.5, after=1)
    for _ in range(2):
        p("_" * 98, size=8, after=0)

page_break()
doc.add_heading("F5 — Registro fotográfico", level=2)
p("Fotos são **obrigatórias no pôster**. Regras: sem rostos, sem logotipos de "
  "empresas, **sem nomes de provedores legíveis nas plaquetas**, sem placas de "
  "veículos e sem fachadas/nomes de rua identificáveis. Se não der para evitar, "
  "fotografe e marque “desfocar” — o desfoque é feito antes de entrar no TCC.",
  size=9.5)
p("Fotos que precisamos ter:", bold=True, size=9.5)
bullets(["poste congestionado (visão geral)", "vão com cabo baixo sobre a via",
         "sobra de cabo enrolada no poste", "caixa de emenda junto ao poste",
         "cabo caído ou solto", "cabo de telecom muito próximo da rede elétrica",
         "equipe de telecom: escada nos cabos / via sem sinalização",
         "medição sendo feita (instrumento em uso)"])
table(["Nº foto", "Data", "Poste/trecho", "O que mostra", "Desfocar?"],
      [], [1.6, 2.0, 2.8, 8.2, 2.8], blank_rows=14, row_height=0.65)

page_break()
doc.add_heading("3  Depois do campo — o que me enviar", level=1)
bullets(["planilha preenchida (ou fotos legíveis das fichas);",
         "fotos com a lista de numeração;",
         "respostas das entrevistas (F4) e observações de equipes (F3);",
         "documentos da distribuidora: norma de compartilhamento, nº de "
         "ocupantes, notificações e registros de ocorrências (anonimizados);",
         "modelo e precisão do instrumento de medição."])
p("Com isso eu escrevo os capítulos de métodos, resultados e discussão, monto "
  "tabelas e gráficos e atualizo pôster e apresentação.")

doc.add_heading("Anexo A — Modelo de autorização da distribuidora", level=1)
p("AUTORIZAÇÃO PARA REALIZAÇÃO DE ESTUDO DE CASO", bold=True,
  align=WD_ALIGN_PARAGRAPH.CENTER)
p("A [nome da organização], inscrita no CNPJ [nº], autoriza [nome completo "
  "do aluno], aluno do curso de Especialização em Engenharia de Segurança do "
  "Trabalho do Programa de Educação Continuada em Engenharia da Escola "
  "Politécnica da Universidade de São Paulo, a realizar estudo de caso para "
  "sua monografia, compreendendo: (a) levantamento visual e medições, a partir "
  "do solo, da ocupação de postes de sua rede de distribuição por cabos de "
  "telecomunicações; (b) entrevistas voluntárias e anônimas com eletricistas; "
  "(c) consulta a normas técnicas, registros de ocupantes, notificações e "
  "ocorrências relacionadas ao compartilhamento de postes; e (d) registro "
  "fotográfico.")
p("A autorização fica condicionada a que o trabalho não identifique a "
  "organização, seus trabalhadores, as empresas ocupantes ou terceiros, "
  "inclusive em fotografias, e que as informações sejam usadas exclusivamente "
  "para fins acadêmicos.")
p("[Cidade], ____ de ______________ de 2026.")
p("\n\n______________________________________\n[Nome e cargo do responsável]")

doc.save(OUT)
print(f"OK: {OUT}")
