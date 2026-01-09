import os
import json
import pandas as pd
import matplotlib.pyplot as plt

# ============================================
# PERGUNTAS PARA PERSONALIZAR TÍTULOS
# ============================================

deck_tipo = input("Informe o tipo de DECK (ONS ou EPE): ").strip().upper()
while deck_tipo not in ["ONS", "EPE"]:
    deck_tipo = input("Valor inválido. Digite apenas ONS ou EPE: ").strip().upper()

deck_ano = input("Informe o ano do DECK (ex: 2026): ").strip()
while not deck_ano.isdigit():
    deck_ano = input("Ano inválido. Digite apenas números (ex: 2026): ").strip()

#TITULO_COMPLEMENTO = f"{deck_tipo} {deck_ano}"
TITULO_COMPLEMENTO = f"{deck_tipo} "

# ============================================
# CONFIGURAÇÕES PRINCIPAIS
# ============================================

PASTA_COM_GV  = "com_GV"      # CSV com GV
PASTA_SEM_GV  = "sem_GV"      # CSV sem GV
PASTA_SAIDA   = "saida_GV"    # gráficos + Excel

ARQ_BARRAS_JSON = "tensao1.json"  # seu JSON com limite1/limite2/outros

# Índices das colunas (0 = primeira coluna)
# 1 = coluna B (Nome), 2 = coluna C (Tensão p.u.)
IDX_BARRA  = 1
IDX_TENSAO = 2

NOME_ARQUIVO_SAIDA = "tensao_comparacao_GV.xlsx"

TITULO_GERAL = "Distribuição de Tensão nas subestações vizinhas da GV do Brasil"

Y_MIN = 0.90
Y_MAX = 1.15
NUM_DIV_Y = 10

STEP_X_LABELS = 1   # 1 = escreve todas as barras no eixo X

COR_COM_GV = "#167EDF"   # azul
COR_SEM_GV = "#EC3616"   # vermelho

# Aumentar fontes (estilo apresentação)
plt.rcParams.update({
    "font.size": 11,
    "axes.titlesize": 18,
    "axes.labelsize": 13,
    "xtick.labelsize": 9,
    "ytick.labelsize": 9,
    "legend.fontsize": 11
})

# ============================================
# 1) Ler JSON com as barras (limite1 / limite2 / outros)
# ============================================

with open(ARQ_BARRAS_JSON, "r", encoding="utf-8") as f:
    data_json = json.load(f)

barras_lim1 = [str(b) for b in data_json.get("limite1", [])]
barras_lim2 = [str(b) for b in data_json.get("limite2", [])]
barras_outros = [str(b) for b in data_json.get("outros", [])]

# vamos usar só limite1 + limite2
barras_todas = barras_lim1 + barras_lim2

barras_norm_lim1 = [b.strip().upper() for b in barras_lim1]
barras_norm_lim2 = [b.strip().upper() for b in barras_lim2]
barras_norm_todas = [b.strip().upper() for b in barras_todas]

print(f"Carregadas {len(barras_lim1)} barras de LIMITE 1")
print(f"Carregadas {len(barras_lim2)} barras de LIMITE 2")
print(f"Ignorando, por enquanto, {len(barras_outros)} barras em 'outros'.")

# ============================================
# 2) Preparar pastas e listar CSVs
# ============================================

os.makedirs(PASTA_COM_GV, exist_ok=True)
os.makedirs(PASTA_SEM_GV, exist_ok=True)
os.makedirs(PASTA_SAIDA,   exist_ok=True)

arquivos_com = {f for f in os.listdir(PASTA_COM_GV)
                if f.lower().endswith(".csv")}
arquivos_sem = {f for f in os.listdir(PASTA_SEM_GV)
                if f.lower().endswith(".csv")}

print(f"\nArquivos CSV na pasta COM GV ({PASTA_COM_GV}): {len(arquivos_com)}")
print(f"Arquivos CSV na pasta SEM GV ({PASTA_SEM_GV}): {len(arquivos_sem)}")

if len(arquivos_com) != len(arquivos_sem):
    print("\n[AVISO] As pastas têm quantidades diferentes de arquivos!")
    print("  -> COM GV :", len(arquivos_com))
    print("  -> SEM GV :", len(arquivos_sem))

arquivos_comuns = sorted(list(arquivos_com & arquivos_sem))
so_com = sorted(list(arquivos_com - arquivos_sem))
so_sem = sorted(list(arquivos_sem - arquivos_com))

if so_com:
    print("\n[AVISO] Existem arquivos APENAS na pasta COM GV; serão ignorados:")
    for a in so_com:
        print("   -", a)

if so_sem:
    print("\n[AVISO] Existem arquivos APENAS na pasta SEM GV; serão ignorados:")
    for a in so_sem:
        print("   -", a)

print(f"\nCasos que serão processados: {len(arquivos_comuns)}")

if not arquivos_comuns:
    print("\nNenhum arquivo CSV em comum entre as duas pastas. Encerrando.")
    raise SystemExit

abas_excel = {}

# ======================================================
# Função auxiliar para plotar um gráfico de uma série
# ======================================================
def plotar_tensao_serie(df, coluna, nome_caso, limite_tipo, nome_fig, cor):
    """
    df: DataFrame com colunas ['Barra', coluna]
    coluna: 'Com a GV' ou 'Sem a GV'
    nome_caso: nome base do arquivo (ex: 'Caso1')
    limite_tipo: 'Limite 1' ou 'Limite 2' (pra tabela)
    nome_fig: caminho do arquivo de saída (.png)
    cor: cor da barra
    """
    if df.empty:
        print(f"    -> Nenhuma barra para {nome_caso} - {limite_tipo}, não será gerado gráfico.")
        return

    x = range(len(df))
    larg = 0.6

    fig, ax = plt.subplots(figsize=(26, 8))

    # Linhas horizontais (zorder baixo)
    passo_y = (Y_MAX - Y_MIN) / NUM_DIV_Y
    y_ticks = [Y_MIN + i * passo_y for i in range(NUM_DIV_Y + 1)]

    for y in y_ticks:
        ax.axhline(
            y,
            color="gray",
            linestyle="-",
            linewidth=0.8,
            alpha=0.4,
            zorder=1
        )

    # Barras
    valores = df[coluna].values
    bars = ax.bar(
        x,
        valores,
        width=larg,
        color=cor,
        edgecolor="#555555",
        linewidth=0.3,
        zorder=3,
        label=coluna
    )

    # Rótulos de valor em p.u acima de cada barra
    for xi, yi in zip(x, valores):
        if pd.isna(yi):
            continue
        ax.text(
            xi,
            yi + 0.002,              # pequeno offset acima da barra
            f"{yi:.3f}",             # 3 casas decimais
            ha="center",
            va="bottom",
            fontsize=8,
            rotation=90,
            zorder=4
        )

    # Espaço lateral
    ax.set_xlim(-1, len(df))
    ax.set_xticks(range(len(df)))
    ax.set_xticklabels(df["Barra"], rotation=90)

    ax.set_ylim(Y_MIN, Y_MAX)
    ax.set_yticks(y_ticks)

    ax.set_ylabel("Tensão [pu]")

    # ---- TÍTULO: usa nome do arquivo principal ----
    nome_caso_legivel = nome_caso.replace("_", " ")
    ax.set_title(
        f"{TITULO_GERAL} – {deck_tipo} - {nome_caso_legivel}",
        fontweight="bold"
    )
    """ax.set_title(
        f"{TITULO_GERAL} – {deck_tipo} - {nome_caso_legivel} * {deck_ano}",
        fontweight="bold"
    )"""
    # ---- TABELA DO LIMITE NO CANTO SUPERIOR DIREITO ----
    tbl = None
    if limite_tipo == "Limite 1":
        table_data = [
            ["Tensão nominal [kV]", "Condição de operativa normal [p.u.]", "Condição de operativa sob contingência [p.u.]"],
            ["< 230",              "0,95 a 1,05",       "0,90 a 1,05"],
            ["230 a 345",          "0,95 a 1,05",       "0,90 a 1,05"],
        ]
        tbl = ax.table(
            cellText=table_data,
            cellLoc="center",
            colWidths=[0.25, 0.26, 0.33],
            bbox=[0.68, 0.72, 0.30, 0.23],
            zorder=5           # MAIS ALTO que as linhas e barras
        )
    elif limite_tipo == "Limite 2":
        table_data = [
            ["Tensão nominal [kV]", "Condição de operativa normal [p.u.]", "Condição de operativa sob contingência [p.u.]"],
            ["500",                 "1,0 a 1,1",         "0,95 a 1,1"],
            ["525",                 "0,95 a 1,048",      "0,90 a 1,048"]
        ]
        tbl = ax.table(
            cellText=table_data,
            cellLoc="center",
            colWidths=[0.25, 0.26, 0.33],
            bbox=[0.68, 0.72, 0.30, 0.23],
            zorder=5
        )

    if tbl is not None:
        tbl.auto_set_font_size(False)
        tbl.set_fontsize(8)
        tbl.scale(0.80, 1.0)

        # --- retirar transparência e reforçar borda ---
        for (i, j), cell in tbl.get_celld().items():
            cell.set_facecolor("white")     # fundo branco sólido
            cell.set_edgecolor("black")     # bordas pretas
            cell.set_linewidth(0.8)         # linhas mais visíveis

    ax.legend(
        loc="upper center",
        bbox_to_anchor=(0.5, -0.20),
        ncol=1,
        frameon=False
    )

    plt.tight_layout()
    plt.savefig(nome_fig, dpi=300, bbox_inches="tight")
    plt.close()

    print(f"    -> Gráfico salvo: {nome_fig}")

# ============================================
# 3) Loop dos casos
# ============================================

for nome_arq in arquivos_comuns:
    caminho_com = os.path.join(PASTA_COM_GV, nome_arq)
    caminho_sem = os.path.join(PASTA_SEM_GV, nome_arq)

    print(f"\nProcessando caso: {nome_arq}")

    try:
        # -------- LER CSV --------
        df_com_raw = pd.read_csv(caminho_com, sep=';', decimal=',', encoding="latin1")
        df_sem_raw = pd.read_csv(caminho_sem, sep=';', decimal=',', encoding="latin1")

        df_com = pd.DataFrame({
            "Barra_norm": df_com_raw.iloc[:, IDX_BARRA].astype(str).str.strip().str.upper(),
            "Barra":      df_com_raw.iloc[:, IDX_BARRA].astype(str),
            "Tensao":     pd.to_numeric(df_com_raw.iloc[:, IDX_TENSAO], errors="coerce")
        })

        df_sem = pd.DataFrame({
            "Barra_norm": df_sem_raw.iloc[:, IDX_BARRA].astype(str).str.strip().str.upper(),
            "Barra":      df_sem_raw.iloc[:, IDX_BARRA].astype(str),
            "Tensao":     pd.to_numeric(df_sem_raw.iloc[:, IDX_TENSAO], errors="coerce")
        })

        # Filtra só barras que estão em limite1 ou limite2 (barras_todas)
        df_com_f = df_com[df_com["Barra_norm"].isin(barras_norm_todas)].copy()
        df_sem_f = df_sem[df_sem["Barra_norm"].isin(barras_norm_todas)].copy()

        # Média caso tenha repetição da mesma barra
        df_com_f = df_com_f.groupby("Barra_norm", as_index=False)["Tensao"].mean()
        df_sem_f = df_sem_f.groupby("Barra_norm", as_index=False)["Tensao"].mean()

        # Monta base na ORDEM do JSON (limite1 + limite2)
        base = pd.DataFrame({"Barra_norm": barras_norm_todas, "Barra": barras_todas})
        base = base.merge(df_com_f, on="Barra_norm", how="left")
        base = base.merge(df_sem_f, on="Barra_norm", how="left", suffixes=("_com", "_sem"))

        base.rename(columns={
            "Tensao_com": "Com a GV",
            "Tensao_sem": "Sem a GV"
        }, inplace=True)

        # Mantém apenas barras que existem nos dois casos
        base = base.dropna(subset=["Com a GV", "Sem a GV"])

        if base.empty:
            print("  -> Nenhuma dessas barras (limite1/limite2) encontrada neste caso. Pulando.")
            continue

        # Guarda no Excel (todas as barras deste caso)
        nome_aba = os.path.splitext(nome_arq)[0][:31]  # nome da aba
        abas_excel[nome_aba] = base.copy()

        # ========= Separar em limite 1 e limite 2 =========

        base_lim1 = base[base["Barra_norm"].isin(barras_norm_lim1)].copy()
        base_lim2 = base[base["Barra_norm"].isin(barras_norm_lim2)].copy()

        # Reordenar pela ordem do JSON dentro de cada limite
        if not base_lim1.empty:
            base_lim1 = (
                base_lim1
                .set_index("Barra_norm")
                .loc[barras_norm_lim1]
                .dropna(subset=["Com a GV", "Sem a GV"], how="any")
                .reset_index()
            )

        if not base_lim2.empty:
            base_lim2 = (
                base_lim2
                .set_index("Barra_norm")
                .loc[barras_norm_lim2]
                .dropna(subset=["Com a GV", "Sem a GV"], how="any")
                .reset_index()
            )

        nome_base = os.path.splitext(nome_arq)[0]

        # ============================================
        # 4) GRÁFICOS SEPARADOS POR LIMITE E GV
        # ============================================

        # ---- Limite 1 - COM e SEM GV ----
        if not base_lim1.empty:
            caminho_fig_lim1_com = os.path.join(
                PASTA_SAIDA,
                f"{nome_base}_Lim1_ComGV.png"
            )
            caminho_fig_lim1_sem = os.path.join(
                PASTA_SAIDA,
                f"{nome_base}_Lim1_SemGV.png"
            )

            plotar_tensao_serie(
                base_lim1[["Barra", "Com a GV"]],
                "Com a GV",
                nome_base,
                "Limite 1",
                caminho_fig_lim1_com,
                COR_COM_GV
            )

            plotar_tensao_serie(
                base_lim1[["Barra", "Sem a GV"]],
                "Sem a GV",
                nome_base,
                "Limite 1",
                caminho_fig_lim1_sem,
                COR_SEM_GV
            )
        else:
            print("  -> Nenhuma barra de Limite 1 neste caso.")

        # ---- Limite 2 - COM e SEM GV ----
        if not base_lim2.empty:
            caminho_fig_lim2_com = os.path.join(
                PASTA_SAIDA,
                f"{nome_base}_Lim2_ComGV.png"
            )
            caminho_fig_lim2_sem = os.path.join(
                PASTA_SAIDA,
                f"{nome_base}_Lim2_SemGV.png"
            )

            plotar_tensao_serie(
                base_lim2[["Barra", "Com a GV"]],
                "Com a GV",
                nome_base,
                "Limite 2",
                caminho_fig_lim2_com,
                COR_COM_GV
            )

            plotar_tensao_serie(
                base_lim2[["Barra", "Sem a GV"]],
                "Sem a GV",
                nome_base,
                "Limite 2",
                caminho_fig_lim2_sem,
                COR_SEM_GV
            )
        else:
            print("  -> Nenhuma barra de Limite 2 neste caso.")

    except Exception as e:
        print(f"  !! Erro ao processar {nome_arq}: {e}")

# ============================================
# 5) Salvar Excel (uma aba por caso, com todas barras de limite1+limite2)
# ============================================

if abas_excel:
    caminho_excel_saida = os.path.join(PASTA_SAIDA, NOME_ARQUIVO_SAIDA)
    with pd.ExcelWriter(caminho_excel_saida, engine="openpyxl") as writer:
        for nome_aba, df_res in abas_excel.items():
            df_res.to_excel(writer, sheet_name=nome_aba, index=False)

    print(f"\nArquivo Excel final criado: {caminho_excel_saida}")
else:
    print("\nNenhum caso gerou saída.")
