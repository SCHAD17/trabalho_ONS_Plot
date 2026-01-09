import pandas as pd
import matplotlib.pyplot as plt
import numpy as np
from pathlib import Path

# =========================
# CONFIG
# =========================
excel_path = "Curto-Circuito_avaliacao.xlsx"
sheet_name = "Curto-Circuito"

out_dir = Path("Saida_Anafas")
out_dir.mkdir(parents=True, exist_ok=True)

# =========================
# LEITURA (cabeçalho em 3 linhas)
# =========================
df = pd.read_excel(excel_path, sheet_name=sheet_name, header=[0, 1, 2])

# "achata" colunas multi-índice para string única
def flatten_columns(cols):
    flat = []
    for c in cols:
        parts = []
        for p in c:
            p = "" if p is None else str(p).strip()
            if p and not p.lower().startswith("unnamed"):
                parts.append(p)
        flat.append(" | ".join(parts))
    return flat

df.columns = flatten_columns(df.columns)

# remove linhas totalmente vazias
df = df.dropna(how="all")

# =========================
# FUNÇÃO: pegar coluna por "contém textos"
# =========================
def find_col(*must_contain):
    mc = [m.lower() for m in must_contain]
    for col in df.columns:
        c = col.lower()
        ok = all(m in c for m in mc)
        if ok:
            return col
    raise ValueError(
        f"Não achei coluna contendo: {must_contain}. "
        f"Colunas disponíveis:\n{df.columns.tolist()}"
    )

# Colunas básicas
name_col = find_col("nome")  # "Identificação | NOME" ou semelhante

# Trifásico / Monofásico / Bifásico-Terra
tri_antes  = find_col("trifásico", "mod", "antes")
tri_depois = find_col("trifásico", "mod", "depois")

mono_antes  = find_col("monofásico", "mod", "antes")
mono_depois = find_col("monofásico", "mod", "depois")

bi_antes  = find_col("bifásico", "mod", "antes")      # "Bifásico-Terra"
bi_depois = find_col("bifásico", "mod", "depois")

faults = [
    ("Níveis de Curto-Circuito Trifásico (3F)", tri_antes, tri_depois, "3F"),
    ("Níveis de Curto-Circuito Monofásico (1F)", mono_antes, mono_depois, "1F"),
    ("Níveis de Curto-Circuito Bifásico-Terra (2FT)", bi_antes, bi_depois, "2FT"),
]

# =========================
# PLOT (uma série por figura)
# =========================
def plot_single_series(title, y_col, legend_label, color, out_file):
    # mantém ordem do Excel
    plot_df = df[[name_col, y_col]].copy()
    plot_df = plot_df.rename(columns={name_col: "NOME", y_col: "VALOR"})

    plot_df["NOME"] = plot_df["NOME"].astype(str)
    plot_df["VALOR"] = pd.to_numeric(plot_df["VALOR"], errors="coerce")

    plot_df = plot_df.dropna(subset=["NOME", "VALOR"])

    x_labels = plot_df["NOME"].tolist()
    y_vals = plot_df["VALOR"].to_numpy()

    n = len(x_labels)
    x = np.arange(n)

    fig, ax = plt.subplots(figsize=(24, 6))
    bars = ax.bar(x, y_vals, color=color, label=legend_label)

    ax.set_title(title, fontsize=14, fontweight="bold")
    ax.set_ylabel("Corrente de Falta [kA]")

    ax.set_xticks(x)
    ax.set_xticklabels(x_labels, rotation=90, fontsize=8)

    # sem espaço nas laterais
    ax.set_xlim(-0.5, n - 0.5)
    ax.margins(x=0)

    ax.grid(axis="y", linestyle="--", alpha=0.5)
    ax.set_axisbelow(True)

    y_max = float(np.nanmax(y_vals)) if len(y_vals) else 1.0
    ax.set_ylim(0, y_max * 1.18)

    offset = y_max * 0.015 

    # valores nas barras
    for r in bars:
        h = r.get_height()
        
        ax.text(
            r.get_x() + r.get_width() / 2,
            h +  offset,
            f"{h:.2f}",
            ha="center",
            va="bottom",
            fontsize=7,
            rotation=90
        )

    # legenda mais baixa
    ax.legend(
        loc="upper center",
        bbox_to_anchor=(0.5, -0.33),
        ncol=1,
        frameon=False
    )

    plt.tight_layout()
    fig.savefig(out_file, dpi=300, bbox_inches="tight")
    plt.close(fig)

# =========================
# GERAR 6 IMAGENS
# =========================
for title, col_antes, col_depois, code in faults:
    # Sem GV = Antes (azul)
    plot_single_series(
        title=f"{title} ",
        y_col=col_antes,
        legend_label="Sem entrada da GV",
        color="tab:blue",
        out_file=out_dir / f"{code}_sem_GV.png"
    )

    # Com GV = Depois (vermelho)
    plot_single_series(
        title=f"{title} ",
        y_col=col_depois,
        legend_label="Com entrada da GV",
        color="tab:red",
        out_file=out_dir / f"{code}_com_GV.png"
    )

print("✅ Imagens geradas em:", out_dir.resolve())
