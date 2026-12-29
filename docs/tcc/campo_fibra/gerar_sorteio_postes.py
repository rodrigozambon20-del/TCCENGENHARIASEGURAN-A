# -*- coding: utf-8 -*-
"""
Sorteia os 60 postes do levantamento de campo a partir do cadastro de postes
ocupados (planilha "Postes - tensão e ocupação", aba Postes, a partir da linha 9:
Ponto MIG | Latitude | Longitude | Nº de empresas | Ocupação clandestina?).

Estratos (sem limite oficial de perímetro urbano no cadastro):
  URBANO = núcleo compacto: poste com >= 12 postes ocupados num raio de 200 m,
           ligado a outros assim a menos de 150 m, em grupo de >= 20 postes;
  RURAL  = demais (linhas ao longo de estradas).
Amostra aleatória simples em cada estrato (30 + 30) e 10 reservas por estrato,
semente fixa (reprodutível). Lista ordenada por rota (vizinho mais próximo).

As coordenadas identificam a rede: a saída NÃO vai para o repositório.
Uso: python3 gerar_sorteio_postes.py <cadastro.xlsx> <pasta_saida>
"""
import sys, math, random, collections, os
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.worksheet.table import Table, TableStyleInfo
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt

SEMENTE = 20270105          # 1º dia de campo
N_AMOSTRA, N_RESERVA = 30, 10
RAIO_DENS, MIN_VIZ, LIGA, MIN_GRUPO = 200, 12, 150, 20

entrada, saida = sys.argv[1], sys.argv[2]
os.makedirs(saida, exist_ok=True)
wb = openpyxl.load_workbook(entrada, data_only=True)
P = [dict(mig=r[1], lat=r[2], lon=r[3], emp=r[4], cl=r[5])
     for r in wb["Postes"].iter_rows(min_row=9, values_only=True) if isinstance(r[1], int)]
n = len(P)
kx = math.cos(math.radians(abs(sum(p["lat"] for p in P) / n))) * 111320
for p in P:
    p["x"], p["y"] = p["lon"] * kx, p["lat"] * 111320
d = lambda a, b: math.hypot(a["x"] - b["x"], a["y"] - b["y"])

viz = [[j for j in range(n) if j != i and d(P[i], P[j]) < RAIO_DENS] for i in range(n)]
denso = [len(v) >= MIN_VIZ for v in viz]
grupo, g = [-1] * n, 0
for i in range(n):
    if denso[i] and grupo[i] < 0:
        pilha, grupo[i] = [i], g
        while pilha:
            u = pilha.pop()
            for v in viz[u]:
                if denso[v] and grupo[v] < 0 and d(P[u], P[v]) < LIGA:
                    grupo[v] = g; pilha.append(v)
        g += 1
tam = collections.Counter(x for x in grupo if x >= 0)
nucleos = sorted([k for k, t in tam.items() if t >= MIN_GRUPO], key=lambda k: -tam[k])
nome_nucleo = {k: f"N{i + 1}" for i, k in enumerate(nucleos)}
for i, p in enumerate(P):
    urb = grupo[i] in nome_nucleo
    p["estrato"] = "Urbano" if urb else "Rural"
    p["nucleo"] = nome_nucleo.get(grupo[i], "—")

def rota(lista):
    """Ordena por vizinho mais próximo, começando pelo poste mais ao norte."""
    if not lista:
        return []
    resto = sorted(lista, key=lambda p: -p["lat"])
    feito = [resto.pop(0)]
    while resto:
        k = min(range(len(resto)), key=lambda j: d(feito[-1], resto[j]))
        feito.append(resto.pop(k))
    return feito

rng = random.Random(SEMENTE)
sorteio = {}
for est, letra in (("Urbano", "U"), ("Rural", "R")):
    pop = sorted([p for p in P if p["estrato"] == est], key=lambda p: p["mig"])
    sel = rng.sample(pop, N_AMOSTRA + N_RESERVA)
    amostra, reserva = rota(sel[:N_AMOSTRA]), sel[N_AMOSTRA:]
    for i, p in enumerate(amostra, 1):
        p["cod"] = f"{letra}-{i:02d}"
    for i, p in enumerate(reserva, 1):
        p["cod"] = f"{letra}R-{i:02d}"
    sorteio[est] = (pop, amostra, reserva)

# ----------------------------------------------------------------- planilha --
out = openpyxl.Workbook()
neg, cab = Font(bold=True), PatternFill("solid", fgColor="DDEBF7")
def aba(ws, titulo, linhas, larg):
    ws.append([titulo]); ws["A1"].font = Font(bold=True, size=12)
    ws.append(list(linhas[0]))
    for c in ws[2]:
        c.font, c.fill = neg, cab
        c.alignment = Alignment(wrap_text=True, vertical="center")
    for l in linhas[1:]:
        ws.append(list(l))
    for i, w in enumerate(larg):
        ws.column_dimensions[chr(65 + i)].width = w
    ws.freeze_panes = "A3"

CAB = ["Código", "Ordem na rota", "Estrato", "Núcleo", "Ponto (MIG)", "Latitude", "Longitude",
       "Empresas (cadastro)", "Mapa", "Situação (levantado / substituído)", "Motivo da substituição"]
def linhas(lista, rotear=True):
    L = [CAB]
    for i, p in enumerate(lista, 1):
        L.append([p["cod"], i if rotear else "", p["estrato"], p["nucleo"], p["mig"],
                  round(p["lat"], 7), round(p["lon"], 7), p["emp"],
                  f'=HYPERLINK("https://www.google.com/maps?q={p["lat"]:.7f},{p["lon"]:.7f}","abrir")',
                  "", ""])
    return L
L = [CAB]
for est in ("Urbano", "Rural"):
    L += linhas(sorteio[est][1])[1:]
ws = out.active; ws.title = "Amostra"
aba(ws, "Postes sorteados — levantar nesta ordem (por estrato)", L,
    [8, 8, 9, 8, 10, 12, 12, 11, 8, 22, 30])
R = [CAB]
for est in ("Urbano", "Rural"):
    R += linhas(sorteio[est][2], rotear=False)[1:]
aba(out.create_sheet("Reservas"), "Reservas — usar na ordem (UR-01, UR-02…; RR-01…)", R,
    [8, 8, 9, 8, 10, 12, 12, 11, 8, 22, 30])

# representatividade
rep = [["Empresas no poste", "Urbano — cadastro (%)", "Urbano — amostra (%)",
        "Rural — cadastro (%)", "Rural — amostra (%)"]]
for e in (1, 2, 3, 4, 5):
    lin = [e]
    for est in ("Urbano", "Rural"):
        pop, am, _ = sorteio[est]
        lin += [round(100 * sum(p["emp"] == e for p in pop) / len(pop), 1),
                round(100 * sum(p["emp"] == e for p in am) / len(am), 1)]
    rep.append(lin)
rep.append(["Postes", len(sorteio["Urbano"][0]), N_AMOSTRA, len(sorteio["Rural"][0]), N_AMOSTRA])
aba(out.create_sheet("Representatividade"), "Amostra × cadastro: distribuição por número de empresas",
    rep, [18, 20, 20, 20, 20])

nU, nR = len(sorteio["Urbano"][0]), len(sorteio["Rural"][0])
WU, WR = nU / n, nR / n
var = (WU ** 2 * .25 / N_AMOSTRA * (1 - N_AMOSTRA / nU) + WR ** 2 * .25 / N_AMOSTRA * (1 - N_AMOSTRA / nR))
mU = 1.96 * math.sqrt(.25 / N_AMOSTRA * (1 - N_AMOSTRA / nU))
mR = 1.96 * math.sqrt(.25 / N_AMOSTRA * (1 - N_AMOSTRA / nR))
met = out.create_sheet("Método")
for t in [
    "Como a amostra foi sorteada",
    f"Base: cadastro de {n} postes com ocupante de telecomunicações (dez/2026).",
    f"Estrato urbano: núcleos compactos — poste com pelo menos {MIN_VIZ} postes ocupados num raio de "
    f"{RAIO_DENS} m, ligados entre si a menos de {LIGA} m, em grupos de pelo menos {MIN_GRUPO} postes "
    f"({len(nucleos)} núcleos, {nU} postes). Estrato rural: os demais ({nR} postes, linhas ao longo de estradas).",
    f"Sorteio: amostra aleatória simples de {N_AMOSTRA} postes por estrato e {N_RESERVA} reservas, "
    f"semente {SEMENTE} (o mesmo arquivo de entrada gera sempre a mesma lista).",
    "Ordem: dentro de cada estrato, rota pelo vizinho mais próximo, a partir do poste mais ao norte.",
    "Substituição: só se o poste não existir, não tiver cabo de telecom, estiver inacessível ou em "
    "local inseguro. Anote o motivo e use a próxima reserva do mesmo estrato, na ordem.",
    f"Precisão (proporção de 50%, IC 95%): ±{100 * mU:.1f} p.p. no urbano, ±{100 * mR:.1f} p.p. no "
    f"rural e ±{196 * math.sqrt(var):.1f} p.p. no total ponderado (pesos {WU:.3f} e {WR:.3f}).",
    "Resultados totais devem ser ponderados pelo peso de cada estrato (a planilha de dados faz isso "
    "se você informar o estrato de cada poste).",
    "Não levar ao campo a informação de quais ocupantes têm contrato: a medição deve ser cega.",
    "Coordenadas identificam a rede: este arquivo não vai para o TCC nem para o repositório.",
]:
    met.append([t])
met["A1"].font = Font(bold=True, size=12); met.column_dimensions["A"].width = 140
for c in met["A"]:
    c.alignment = Alignment(wrap_text=True)
out.move_sheet("Método", offset=-3)
arq = os.path.join(saida, "Sorteio_60_Postes.xlsx")
out.save(arq)

# ------------------------------------------------------------------- mapa ---
fig, ax = plt.subplots(figsize=(9, 8.5), dpi=130)
for est, cor in (("Rural", "#9ae6b4"), ("Urbano", "#fbd38d")):
    pts = [p for p in P if p["estrato"] == est]
    ax.scatter([p["x"] for p in pts], [p["y"] for p in pts], s=3, c=cor, label=f"{est} — cadastro ({len(pts)})")
for est, cor in (("Rural", "#276749"), ("Urbano", "#c05621")):
    am = sorteio[est][1]
    ax.scatter([p["x"] for p in am], [p["y"] for p in am], s=26, c=cor, edgecolors="black",
               linewidths=.4, label=f"{est} — sorteados ({N_AMOSTRA})", zorder=3)
for k in nucleos:
    pts = [P[i] for i in range(n) if grupo[i] == k]
    ax.annotate(nome_nucleo[k], (sum(p["x"] for p in pts) / len(pts), sum(p["y"] for p in pts) / len(pts)),
                fontsize=8, xytext=(6, 6), textcoords="offset points")
ax.set_aspect("equal"); ax.set_xticks([]); ax.set_yticks([])
ax.legend(loc="lower right", fontsize=8); ax.set_title("Postes ocupados e postes sorteados")
fig.savefig(os.path.join(saida, "Mapa_Sorteio.png"), bbox_inches="tight", facecolor="white")
print(f"OK: {arq} | urbano {nU} ({len(nucleos)} núcleos), rural {nR} | "
      f"margens U ±{100*mU:.1f}, R ±{100*mR:.1f}, total ±{196*math.sqrt(var):.1f}")
