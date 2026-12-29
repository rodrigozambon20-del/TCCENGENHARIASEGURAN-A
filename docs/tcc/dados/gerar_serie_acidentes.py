# -*- coding: utf-8 -*-
"""
Gera Serie_Acidentes_2016_2025.xlsx: série de 10 anos de acidentes envolvendo
a rede elétrica, para o TCC sobre ocupação de postes por cabos de telecom.

Fontes:
- ANEEL, Dados Abertos, "Segurança do Trabalho e das Instalações"
  (https://dadosabertos.aneel.gov.br/dataset/seguranca-do-trabalho-e-das-instalacoes),
  baixado automaticamente por este script. Dados mensais por distribuidora,
  inclusive a CERPRO; agregados aqui por ano.
- Abradee (balanços anuais divulgados à imprensa) e Abracopel (anuários):
  valores transcritos à mão, com a fonte de cada um na aba Fontes.

Uso:  python3 gerar_serie_acidentes.py      Requer: pip install openpyxl
      (precisa de acesso a dadosabertos.aneel.gov.br)
"""
import csv
import collections
import io
import urllib.request

from openpyxl import Workbook
from openpyxl.chart import LineChart, BarChart, Reference
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

OUT = "Serie_Acidentes_Brasil_SP_2016_2025.xlsx"
URL = ("https://dadosabertos.aneel.gov.br/dataset/65e3b443-aadf-4d7c-bc61-827101cca4a7/"
       "resource/ebe17185-a400-4f7a-a680-87c7d67f43dc/download/seguranca-trabalho-instalacoes.csv")
ANOS = list(range(2016, 2026))
CAUSAS = {"ANT": "Antena de TV", "CFE": "Cabo energizado no solo ou falha de equipamento",
          "CHO": "Choque elétrico por contato", "CLN": "Ligações clandestinas",
          "CMP": "Construção e manutenção predial", "FUR": "Furto de cabos/equipamentos",
          "GUI": "Operação de guindaste", "OUT": "Outros", "PIP": "Pipa",
          "POD": "Poda de árvore", "PST": "Abalroamento de poste/instalações",
          "TVC": "Serviços de TV a cabo e telefonia"}

# Distribuidoras que atendem SP. Como a base de segurança não informa o estado,
# a lista vem da base INDGER (dados comerciais, nov/2026: consumidores por
# município IBGE 35xxxxx) mais as distribuidoras paulistas incorporadas em
# 2017-2018 (que só aparecem na base até 2017).
SP = {
    "61695227000193": ("Enel SP (Eletropaulo)", 1.00), "33050196000188": ("CPFL Paulista", 1.00),
    "02328280000197": ("Neoenergia Elektro", 0.97), "02302100000106": ("EDP SP", 1.00),
    "04172213000151": ("CPFL Piratininga", 1.00), "07282377000120": ("Energisa Sul-Sudeste", 0.82),
    "53859112000169": ("CPFL Santa Cruz (ex-Jaguari)", 0.91),
    "49313653000110": ("Cetril", 1.0), "52777034000190": ("Cemirim", 1.0), "50235449000107": ("Cerim", 1.0),
    "46598678000119": ("Cerrp", 1.0), "60196987000193": ("Cedrap", 1.0), "57384943000182": ("Ceris", 1.0),
    "50105865000190": ("Cedri", 1.0), "53176038000186": ("Cernhe", 1.0), "55188502000180": ("Cervam", 1.0),
    "49606312000132": ("Ceripa", 1.0), "52548732000114": ("Cermc", 1.0), "44560381000139": ("Cerpro", 1.0),
    # incorporadas (dados até 2017)
    "61015582000174": ("CPFL Leste Paulista", 1.0), "52503802000118": ("CPFL Mococa", 1.0),
    "61116265000144": ("CPFL Santa Cruz (antiga)", 1.0), "60855608000120": ("CPFL Sul Paulista", 1.0),
    "07297359000111": ("EDEVP (Vale Paranapanema)", 1.0), "60942281000123": ("EEB (Bragantina)", 1.0),
    "61416244000144": ("CNEE (Nacional)", 1.0),
}

HEAD = PatternFill("solid", fgColor="16233F")
NOTE = PatternFill("solid", fgColor="FFF8DC")
WHITE = Font(color="FFFFFF", bold=True)
thin = Side(style="thin", color="B8C2D0")
BOX = Border(left=thin, right=thin, top=thin, bottom=thin)


def num(s):
    s = s.strip().replace(".", "").replace(",", ".")
    try:
        return float(s)
    except ValueError:
        return 0.0


def carregar_aneel():
    with urllib.request.urlopen(URL, timeout=300) as r:
        texto = r.read().decode("utf-8")
    soma = collections.defaultdict(float)
    cerpro = collections.defaultdict(float)
    sp = collections.defaultdict(float)
    for row in csv.DictReader(io.StringIO(texto), delimiter=";"):
        k = (row["SigIndicador"], int(row["AnoIndice"]))
        v = num(row["VlrIndiceEnviado"])
        soma[k] += v
        if row["SigAgente"] == "CERPRO":
            cerpro[k] += v
        if row["NumCNPJ"].zfill(14) in SP:
            sp[k] += v
    return soma, cerpro, sp


def terceiros(store, ano, pref, sem_abalroamento=False):
    """Até 2021 a ANEEL publica o total (NACTER/NMOTER); de 2022 em diante,
    só a abertura por causa — o total é a soma das causas."""
    if ano <= 2021:
        return store[(pref, ano)]
    return sum(store[(pref + c, ano)] for c in CAUSAS if not (sem_abalroamento and c == "PST"))


def mortes_trabalhadores(store, ano):
    if ano <= 2021:
        return store[("NMOFUPR", ano)] + store[("NMOFUTE", ano)]
    return store[("NMOPTP", ano)] + store[("NMOTTP", ano)]


def tabela(ws, r0, titulo, cab, linhas, larguras=None):
    ws.cell(row=r0, column=1, value=titulo).font = Font(bold=True, size=12, color="16233F")
    for j, h in enumerate(cab, 1):
        c = ws.cell(row=r0 + 1, column=j, value=h)
        c.fill = HEAD; c.font = WHITE; c.border = BOX
        c.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")
    for i, linha in enumerate(linhas):
        for j, v in enumerate(linha, 1):
            c = ws.cell(row=r0 + 2 + i, column=j, value=v); c.border = BOX
    if larguras:
        for j, w in enumerate(larguras, 1):
            ws.column_dimensions[chr(64 + j)].width = w
    ws.row_dimensions[r0 + 1].height = 45
    return r0 + 2 + len(linhas)


def nota(ws, r, texto):
    c = ws.cell(row=r, column=1, value=texto)
    c.fill = NOTE; c.alignment = Alignment(wrap_text=True, vertical="top")
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=8)
    ws.row_dimensions[r].height = 15 * (1 + len(texto) // 120)


soma, cer, sp = carregar_aneel()
wb = Workbook()

# ----------------------------------------------------------------- Brasil --
ws = wb.active; ws.title = "Brasil"
linhas = []
for a in ANOS:
    linhas.append([a, int(terceiros(soma, a, "NACTER")), int(terceiros(soma, a, "NMOTER")),
                   int(terceiros(soma, a, "NACTER", True)), int(terceiros(soma, a, "NMOTER", True)),
                   int(mortes_trabalhadores(soma, a))])
fim = tabela(ws, 1, "Acidentes com terceiros (população) envolvendo a rede elétrica — Brasil, ANEEL",
             ["Ano", "Acidentes com terceiros (total)", "Mortes de terceiros (total)",
              "Acidentes sem abalroamento de poste", "Mortes sem abalroamento de poste",
              "Mortes de trabalhadores do setor (próprios + terceirizados)"],
             linhas, [8, 16, 16, 18, 18, 22, 12, 12])
nota(ws, fim + 1, "Método: soma, por ano, dos valores mensais informados à ANEEL por todas as "
     "distribuidoras. Até 2021 a ANEEL publica só o total; a partir de 2022 publica a abertura por "
     "causa, e o total passa a incluir 'abalroamento de poste' (veículo contra poste), que soma "
     "milhares de casos sem lesão grave — por isso as colunas 'sem abalroamento' são as comparáveis "
     "com a série anterior. Mortes de trabalhadores: até 2021, indicadores NMOFUPR + NMOFUTE; de 2022 "
     "em diante, mortes por acidente típico de próprios + terceirizados (NMOPTP + NMOTTP) — "
     "definições próximas, não idênticas.")
ch = LineChart(); ch.title = "Mortes de terceiros (ANEEL, sem abalroamento)"; ch.height = 7; ch.width = 16
ch.add_data(Reference(ws, min_col=5, min_row=2, max_row=2 + len(ANOS)), titles_from_data=True)
ch.set_categories(Reference(ws, min_col=1, min_row=3, max_row=2 + len(ANOS)))
ws.add_chart(ch, "J2")

# ------------------------------------------------------------ Brasil x SP --
ws = wb.create_sheet("Brasil x SP")
linhas = []
for a in ANOS:
    ab, mb = terceiros(soma, a, "NACTER", True), terceiros(soma, a, "NMOTER", True)
    asp, msp = terceiros(sp, a, "NACTER", True), terceiros(sp, a, "NMOTER", True)
    linhas.append([a, int(ab), int(mb), int(asp), int(msp), round(asp / ab, 3) if ab else None,
                   int(mortes_trabalhadores(soma, a)), int(mortes_trabalhadores(sp, a))])
fim = tabela(ws, 1, "Acidentes e mortes de terceiros envolvendo a rede elétrica — Brasil e São Paulo (ANEEL)",
             ["Ano", "Brasil — acidentes", "Brasil — mortes", "SP — acidentes", "SP — mortes",
              "Participação de SP nos acidentes", "Brasil — mortes de trabalhadores",
              "SP — mortes de trabalhadores"],
             linhas, [8, 13, 13, 13, 13, 15, 16, 16])
for i in range(len(ANOS)):
    ws.cell(row=3 + i, column=6).number_format = "0.0%"
tot = fim
ws.cell(row=tot, column=1, value="Total 10 anos").font = Font(bold=True)
for col in (2, 3, 4, 5, 7, 8):
    L = chr(64 + col)
    c = ws.cell(row=tot, column=col, value=f"=SUM({L}3:{L}{tot - 1})"); c.font = Font(bold=True)
c = ws.cell(row=tot, column=6, value=f"=D{tot}/B{tot}"); c.number_format = "0.0%"; c.font = Font(bold=True)
nota(ws, tot + 2, "Sem 'abalroamento de poste' a partir de 2022, para a série ficar comparável (ver aba "
     "Brasil). SP = soma das distribuidoras que atendem o estado (aba Distribuidoras SP). Elektro (97% "
     "dos consumidores em SP), CPFL Santa Cruz (91%) e Energisa Sul-Sudeste (82%) também atendem partes "
     "de MS, PR e MG e foram somadas por inteiro: o valor de SP fica levemente superestimado. Referência: "
     "SP tem cerca de 23 milhões das ~95 milhões de unidades consumidoras do país (~24%).")
ch = LineChart(); ch.title = "Mortes de terceiros: Brasil e SP"; ch.height = 7.5; ch.width = 16
ch.add_data(Reference(ws, min_col=3, min_row=2, max_row=2 + len(ANOS)), titles_from_data=True)
ch.add_data(Reference(ws, min_col=5, min_row=2, max_row=2 + len(ANOS)), titles_from_data=True)
ch.set_categories(Reference(ws, min_col=1, min_row=3, max_row=2 + len(ANOS)))
ws.add_chart(ch, "J2")

# ------------------------------------------------------------- Por causa --
ws = wb.create_sheet("Por causa (2022-2025)")
anos_c = [2022, 2023, 2024, 2025]
linhas = []
for c, nome in sorted(CAUSAS.items(), key=lambda kv: kv[1]):
    linhas.append([nome] + [int(soma[("NACTER" + c, a)]) for a in anos_c]
                  + [int(soma[("NMOTER" + c, a)]) for a in anos_c])
fim = tabela(ws, 1, "Acidentes e mortes de terceiros por causa — Brasil, ANEEL",
             ["Causa"] + [f"Acidentes {a}" for a in anos_c] + [f"Mortes {a}" for a in anos_c],
             linhas, [42, 11, 11, 11, 11, 11, 11, 11, 11])
nota(ws, fim + 1, "Destaque para o tema do TCC: 'Serviços de TV a cabo e telefonia' (trabalho de "
     "telecom junto à rede) e 'Cabo energizado no solo'. A abertura por causa só existe a partir de "
     "2022. A ANEEL não tem categoria para acidente de trânsito com cabo de telecom baixo (cabo sem "
     "energia), que precisa de outra fonte (notícias, Corpo de Bombeiros, prefeitura).")

r0 = fim + 4
linhas = []
for c, nome in sorted(CAUSAS.items(), key=lambda kv: kv[1]):
    linhas.append([nome] + [int(sp[("NACTER" + c, a)]) for a in anos_c]
                  + [int(sp[("NMOTER" + c, a)]) for a in anos_c])
fim = tabela(ws, r0, "Acidentes e mortes de terceiros por causa — São Paulo, ANEEL",
             ["Causa"] + [f"Acidentes {a}" for a in anos_c] + [f"Mortes {a}" for a in anos_c], linhas)

# ----------------------------------------------------- Distribuidoras SP --
ws = wb.create_sheet("Distribuidoras SP")
tabela(ws, 1, "Distribuidoras somadas no recorte de São Paulo",
       ["CNPJ", "Distribuidora", "Fração dos consumidores em SP (nov/2026)"],
       [[k, v[0], v[1]] for k, v in SP.items()], [18, 34, 20])

# ----------------------------------------------------------------- CERPRO --
ws = wb.create_sheet("CERPRO")
linhas = []
for a in range(2016, 2027):
    linhas.append([a if a < 2026 else "2026 (jan–nov)", int(terceiros(cer, a, "NACTER")),
                   int(terceiros(cer, a, "NMOTER")), int(cer[("NACTERPST", a)]),
                   int(cer[("NACTERTVC", a)]), int(mortes_trabalhadores(cer, a)),
                   round(cer[("NEMPRP", a)] / 12, 1)])
fim = tabela(ws, 1, "CERPRO — dados informados à ANEEL",
             ["Ano", "Acidentes com terceiros", "Mortes de terceiros", "dos quais: abalroamento de poste",
              "dos quais: TV a cabo/telefonia", "Mortes de trabalhadores", "Empregados próprios (média mensal)"],
             linhas, [16, 14, 14, 18, 18, 14, 18])
nota(ws, fim + 1, "Até 2023 a CERPRO aparece na base com todos os indicadores zerados, inclusive o "
     "número de empregados, o que indica que os dados só passaram a ser informados de fato em 2024. "
     "Não use 2016–2023 como 'zero acidentes'. De 2024 a nov/2026: só abalroamentos de poste, sem "
     "mortes de terceiros. Dado da organização estudada: no TCC, citar sem identificar.")

# ------------------------------------------------------- Abradee/Abracopel --
ws = wb.create_sheet("Abradee e Abracopel")
abradee = {2016: (773, 240), 2017: (863, 252), 2018: (891, 271), 2019: (780, None),
           2020: (826, None), 2021: (836, None), 2022: (756, 270), 2023: (782, 250),
           2024: (685, 257), 2025: (703, 252)}
abracopel = {2016: 599, 2017: 627, 2018: 622, 2019: 697, 2020: 691, 2021: 674,
             2022: 592, 2023: 674, 2024: 759, 2025: 646}
linhas = [[a, abradee[a][0], abradee[a][1] if abradee[a][1] is not None else "não localizado",
           abracopel[a]] for a in ANOS]
fim = tabela(ws, 1, "Séries das associações do setor",
             ["Ano", "Abradee — acidentes com a população e a rede", "Abradee — mortes",
              "Abracopel — mortes por choque elétrico (todas as origens)"],
             linhas, [8, 22, 16, 26])
nota(ws, fim + 1, "Abradee: só distribuidoras associadas; a própria Abradee indica 2017 como início "
     "da série atual (2016 pode ter método diferente). Mortes de 2019 a 2021 não foram localizadas em "
     "fonte publicada. Abracopel: mortes por choque elétrico de qualquer origem (residência, "
     "construção, rede…), levantadas na imprensa; não é recorte da rede de distribuição. "
     "Abracopel, mapa SP 2020–2025: Promissão 1 acidente; Lins 2.")

# ------------------------------------------------------------------ Fontes --
ws = wb.create_sheet("Fontes")
fontes = [
    ("ANEEL — INDGER, dados comerciais (consumidores por município; usado para definir as distribuidoras de SP)",
     "https://dadosabertos.aneel.gov.br/dataset/indger-indicadores-gerenciais-da-distribuicao"),
    ("ANEEL — Segurança do Trabalho e das Instalações (dados abertos, gerado em 05/12/2026)",
     "https://dadosabertos.aneel.gov.br/dataset/seguranca-do-trabalho-e-das-instalacoes"),
    ("Abradee 2016 (773 acidentes, 240 mortes) — Agência Brasil, jul/2017",
     "https://agenciabrasil.ebc.com.br/geral/noticia/2017-07/brasil-teve-773-acidentes-e-240-mortes-em-acidentes-com-redes-eletricas-em"),
    ("Abradee 2017–2018 (252 e 271 mortes) — Agência Brasil, ago/2019",
     "https://agenciabrasil.ebc.com.br/geral/noticia/2019-08/acidentes-envolvendo-energia-eletrica-sobem-em-2018"),
    ("Abradee série de acidentes 2017–2024 — Agência Brasil, mai/2025",
     "https://agenciabrasil.ebc.com.br/geral/noticia/2025-05/rede-eletrica-teve-685-acidentes-em-2024-menor-numero-em-oito-anos"),
    ("Abradee 2022–2023 (270 e 250 mortes) — O Setor Elétrico",
     "https://www.osetoreletrico.com.br/acidentes-fatais-com-a-rede-eletrica-tem-reducao-em-2023-diz-abradee/"),
    ("Abradee 2024 (257 mortes) — Agência Brasil, ago/2025",
     "https://agenciabrasil.ebc.com.br/geral/noticia/2025-08/acidentes-eletricos-mataram-257-pessoas-em-2024"),
    ("Abradee 2025 (703 acidentes, 252 mortes) — Agência Brasil, jul/2026",
     "https://agenciabrasil.ebc.com.br/economia/noticia/2026-07/numero-de-acidentes-com-rede-eletrica-cresceu-no-brasil-em-2025"),
    ("Abracopel 2014–2024 (mortes por choque) — livro 20 anos Abracopel, p. 67",
     "https://abracopel.org/wp-content/uploads/2025/08/versao-digital-ABRACOPEL-24-06-2025.pdf"),
    ("Abracopel 2025 (646 mortes por choque) — Revista Anamaco",
     "https://www.revistaanamaco.com.br/brasil-registrou-646-mortes-por-choque-eletrico-em-2025-aponta-abracopel-"),
    ("Abracopel — mapa de acidentes por município de SP, 2020–2025",
     "https://abracopel.org/wp-content/uploads/2026/08/SP-20-25.png"),
]
tabela(ws, 1, "Fontes", ["Dado", "Endereço"], fontes, [70, 110])

wb.save(OUT)
print("OK:", OUT)
