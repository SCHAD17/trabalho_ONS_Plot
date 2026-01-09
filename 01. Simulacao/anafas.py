import pandas as pd
import matplotlib.pyplot as plt

# ====== LER EXCEL ======
arquivo = "Curto-Circuito.xlsx"
aba = "Curto-Circuito"

df = pd.read_excel(arquivo, sheet_name=aba)
df.columns = [str(c).strip() for c in df.columns]

# ====== COLUNAS ======
x = df["NOME"]        # Coluna B
y = df["MOD_3F(kA)"]  # Coluna D (ajuste se necessário)

# ====== PLOT ======
plt.figure(figsize=(22, 6))

barras = plt.bar(
    x,
    y,
    label="Antes entrada da GV"
)

plt.title(
    "Níveis de Curto-Circuito Trifásico nas Subestações Vizinhas da GV",
    fontsize=14,
    fontweight="bold"
)

plt.ylabel("Corrente de Falta [kA]")
plt.ylim(0, max(y) * 1.15)

plt.xticks(rotation=90, fontsize=8)
plt.grid(axis="y", linestyle="--", alpha=0.5)
plt.legend()

# ====== VALORES EM CIMA DAS COLUNAS ======
for barra in barras:
    altura = barra.get_height()
    plt.text(
        barra.get_x() + barra.get_width() / 2,
        altura,
        f"{altura:.3f}",
        ha="center",
        va="bottom",
        fontsize=8,
        rotation=90
    )

plt.tight_layout()
plt.savefig("trifasico_antes_gv.png", dpi=300)
plt.show()
