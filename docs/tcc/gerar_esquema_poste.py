# -*- coding: utf-8 -*-
"""Gera tcc_figuras/esquema_poste.png: esquema da ocupação do poste, com as distâncias
mínimas da NBR 15214 / contrato-modelo e as zonas da NR-10 para a faixa de 10 a 15 kV.
Na parte superior, as distâncias verticais e os raios estão na mesma escala."""
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib.patches import Rectangle, Circle

fig, ax = plt.subplots(figsize=(7.4, 8.0), dpi=200)
ax.set_xlim(-6, 6); ax.set_ylim(-0.7, 12.0); ax.set_aspect("equal"); ax.axis("off")
cinza, azul, verm, laranja = "#555555", "#2b6cb0", "#c53030", "#dd6b20"
fs = 9

ax.add_patch(Rectangle((-0.18, 0), 0.36, 10.6, color="#bdbdbd", zorder=1))   # poste
ax.plot([-6, 6], [0, 0], color=cinza, lw=1.5)
ax.text(5.9, -0.3, "solo / via", ha="right", va="top", fontsize=8, color=cinza)

y_mt, y_bt, y_t1, y_t2 = 10.45, 9.0, 8.4, 7.9
ax.plot([-1.6, 1.6], [10.2, 10.2], color="#8d6e63", lw=5, zorder=2)          # cruzeta
for x in (-1.4, 0.0, 1.4):
    ax.add_patch(Circle((x, y_mt), 1.38, fill=False, ls="--", lw=0.9, color=laranja, zorder=2))
    ax.add_patch(Circle((x, y_mt), 0.38, color=verm, alpha=0.25, zorder=2))
    ax.plot(x, y_mt, "o", color="black", ms=4, zorder=3)
ax.text(-5.9, y_mt, "Média tensão\n11,9 kV", fontsize=fs, va="center", fontweight="bold")

ax.plot([-0.18, -4.5], [y_bt, y_bt], color="black", lw=2.2, zorder=3)        # BT
ax.text(-4.5, y_bt + 0.12, "Baixa tensão", fontsize=fs, va="bottom", fontweight="bold")

ax.add_patch(Rectangle((-0.6, y_t2), 1.2, y_t1 - y_t2, color=azul, alpha=0.18, zorder=1))
for y in (8.35, 8.2, 8.05, 7.95):
    ax.plot([0.18, 4.0], [y, y - 0.06], color=azul, lw=1.4, zorder=3)
ax.text(4.1, 8.15, "Faixa de\ntelecomunicações\n(500 mm; 100 mm\nentre ocupantes)",
        fontsize=8, va="center", color=azul)

def cota(x, y1, y2, txt, lado="right", yt=None):
    ax.annotate("", xy=(x, y1), xytext=(x, y2), arrowprops=dict(arrowstyle="<->", lw=1.1))
    dx = -0.15 if lado == "right" else 0.15
    ax.text(x + dx, yt if yt else (y1 + y2) / 2, txt, ha=lado, va="center", fontsize=fs)

cota(3.2, y_t1, y_mt, "≥ 1,5 m\n(telecom–MT)", lado="left", yt=9.6)
cota(-3.6, y_t1, y_bt, "≥ 0,6 m\n(telecom–BT)", yt=8.55)
cota(-3.6, 0, y_t2, "altura mínima\ndo cabo no\nmeio do vão")

ax.add_patch(Circle((1.6, 2.6), 0.2, color=verm, alpha=0.25))
ax.text(2.0, 2.6, "Zona de risco NR-10: 0,38 m", fontsize=8.5, va="center")
ax.add_patch(Circle((1.6, 1.85), 0.2, fill=False, ls="--", color=laranja))
ax.text(2.0, 1.85, "Zona controlada NR-10: 1,38 m", fontsize=8.5, va="center")
ax.text(1.4, 1.0, "Parte superior em escala; altura ao solo fora de escala",
        fontsize=7.5, style="italic", color=cinza)
fig.savefig("tcc_figuras/esquema_poste.png", bbox_inches="tight", facecolor="white")
print("OK: tcc_figuras/esquema_poste.png")
