import pandas as pd
from pathlib import Path
from openpyxl import load_workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.chart.label import DataLabelList
import matplotlib.pyplot as plt

# =========================
# CONFIGURAÇÃO
# =========================
ARQ_SEM = Path("Sem.txt")   # ajuste se precisar (ex.: Path(r"C:\...\Sem.txt"))
ARQ_COM = Path("Com.txt")   # ajuste se precisar (ex.: Path(r"C:\...\Com.txt"))

PASTA_SAIDA_NOME = "disjuntor"
NOME_EXCEL = "resultado_completo_GV.xlsx"

COLUNA_COMPARAR = "Cap_%"   # pode trocar por I_tri_kA, I_mono_kA etc.
OFFSET_TEXTO = 1.0          # offset (em unidades do eixo Y) para texto acima das colunas
NOME_EIXO_Y = "Maior Capacidade Nominal"


# =========================
# FUNÇÕES
# =========================
def ptbr_float(v: str):
    """Converte número PT-BR (ex.: 49,4) -> float. Se não for número, retorna None."""
    if v is None:
        return None
    v = v.strip()
    if v in ("", "******"):
        return None
    try:
        return float(v.replace(".", "").replace(",", "."))
    except ValueError:
        return None


def extrair_tabela_completa(caminho_txt: Path) -> pd.DataFrame:
    """
    Extrai TODAS as linhas da tabela principal.
    Corrige o caso em que a coluna Situação não vem preenchida (linha com 12 campos).
    """
    with open(caminho_txt, "r", encoding="latin-1") as f:
        linhas = f.readlines()

    capturar = False
    dados = []

    for linha in linhas:
        # início da tabela (linha de cabeçalho)
        if "X-----X------------X---X-----X" in linha:
            capturar = True
            continue

        if not capturar:
            continue

        l = linha.strip()

        # linhas de dados (começam com número)
        if not l or not l[0].isdigit():
            continue

        partes = l.split()

        # Caso comum: Situação em branco -> só 12 campos
        # Num Nome Area VBase I_mono XR_mono I_tri XR_tri I_bif XR_bif CapDisj Cap_%
        if len(partes) == 12:
            partes.append("")  # Situação vazia

        # Agora precisa ter pelo menos 13
        if len(partes) < 13:
            continue

        dados.append({
            "Num": int(partes[0]),
            "Nome": partes[1],
            "Area": partes[2],  # pode ser 18B etc.
            "VBase_kV": ptbr_float(partes[3]),
            "I_mono_kA": ptbr_float(partes[4]),
            "XR_mono": ptbr_float(partes[5]),
            "I_tri_kA": ptbr_float(partes[6]),
            "XR_tri": ptbr_float(partes[7]),
            "I_bif_kA": ptbr_float(partes[8]),
            "XR_bif": ptbr_float(partes[9]),
            "Cap_Disj_kA": ptbr_float(partes[10]),
            "Cap_%": ptbr_float(partes[11]),
            "Situação": partes[12],
        })

    return pd.DataFrame(dados)


def add_excel_chart_comparativo(ws, titulo: str):
    """
    Gráfico no Excel com 2 séries: VAL_SEM e VAL_COM.
    Com data labels (valor em cima das colunas) e legenda embaixo.
    """
    headers = [c.value for c in ws[1]]
    required = ["Nome", "VAL_SEM", "VAL_COM"]
    if not all(c in headers for c in required):
        return

    col_nome = headers.index("Nome") + 1
    col_sem = headers.index("VAL_SEM") + 1
    col_com = headers.index("VAL_COM") + 1
    max_row = ws.max_row
    if max_row < 2:
        return

    cats = Reference(ws, min_col=col_nome, min_row=2, max_row=max_row)
    vals_sem = Reference(ws, min_col=col_sem, min_row=1, max_row=max_row)
    vals_com = Reference(ws, min_col=col_com, min_row=1, max_row=max_row)

    chart = BarChart()
    chart.type = "col"
    chart.grouping = "clustered"
    chart.title = titulo
    chart.y_axis.title = NOME_EIXO_Y
    chart.x_axis.title = "Barramentos"

    chart.add_data(vals_sem, titles_from_data=True)
    chart.add_data(vals_com, titles_from_data=True)
    chart.set_categories(cats)

    # Data labels (valores em cima)
    chart.dataLabels = DataLabelList()
    chart.dataLabels.showVal = True

    # Legenda embaixo
    chart.legend.position = "b"

    ws.add_chart(chart, "H2")


def salvar_png_comparativo(df_comp: pd.DataFrame, pasta_plots: Path, nome_png: str, offset: float):
    """
    Salva 1 PNG com SEM x COM para TODOS os dados,
    mas PLOTA somente as linhas onde VAL_SEM != 0 ou VAL_COM != 0.
    Cores: azul (SEM), vermelho (COM).
    Valores em cima das colunas com offset.
    Legenda embaixo.
    Sem espaços laterais.
    """
    pasta_plots.mkdir(parents=True, exist_ok=True)
    path_png = pasta_plots / nome_png

    df_plot = df_comp.copy()

    # 🔹 FILTRO: só linhas com dados != 0 (em qualquer um dos dois cenários)
    df_plot = df_plot[
        ((df_plot["VAL_SEM"].fillna(0)) != 0) |
        ((df_plot["VAL_COM"].fillna(0)) != 0)
    ].copy()

    # mantém ordem natural (por Num)
    df_plot = df_plot.sort_values("Num", ascending=True).reset_index(drop=True)

    x = range(len(df_plot))
    width = 0.45

    plt.figure(figsize=(18, 9))

    bars1 = plt.bar(
        [i - width/2 for i in x],
        df_plot["VAL_SEM"].fillna(0),
        width=width,
        label="Sem entrada da GV",
        color="blue"
    )

    bars2 = plt.bar(
        [i + width/2 for i in x],
        df_plot["VAL_COM"].fillna(0),
        width=width,
        label="Com entrada da GV",
        color="red"
    )

    plt.title("Análise de Superação de Disjuntor")
    plt.ylabel(NOME_EIXO_Y)
    plt.xlabel("Subestações")
    plt.xticks(list(x), df_plot["Nome"].astype(str), rotation=90)

    # 🔹 remove espaços laterais
    plt.margins(x=0)
    plt.xlim(-0.5, len(df_plot) - 0.5)

    # Legenda embaixo
    plt.legend(
        loc="upper center",
        bbox_to_anchor=(0.5, -0.20),
        ncol=2,
        frameon=False
    )

    # valores acima das colunas com offset (somente se valor != 0)
    def add_labels(bars):
        for b in bars:
            h = b.get_height()
            if h == 0:
                continue
            plt.text(
                b.get_x() + b.get_width() / 2,
                h + offset,
                f"{h:.1f}",
                ha="center",
                va="bottom",
                fontsize=8
            )

    add_labels(bars1)
    add_labels(bars2)

    plt.tight_layout()
    plt.savefig(path_png, dpi=180, bbox_inches="tight")
    plt.close()

    return path_png


# =========================
# MAIN
# =========================
def main():
    # saída na mesma pasta dos txt
    base_dir = ARQ_SEM.resolve().parent
    pasta_saida = base_dir / PASTA_SAIDA_NOME
    pasta_saida.mkdir(parents=True, exist_ok=True)

    arquivo_excel = pasta_saida / NOME_EXCEL

    # 1) Extrair tudo
    df_sem = extrair_tabela_completa(ARQ_SEM)
    df_com = extrair_tabela_completa(ARQ_COM)

    print(f"[OK] Linhas extraídas SEM_GV: {len(df_sem)}")
    print(f"[OK] Linhas extraídas COM_GV: {len(df_com)}")

    # 2) Comparativo (TODOS os dados) por Num+Nome
    sem_all = df_sem[["Num", "Nome", COLUNA_COMPARAR]].copy().rename(columns={COLUNA_COMPARAR: "VAL_SEM"})
    com_all = df_com[["Num", "Nome", COLUNA_COMPARAR]].copy().rename(columns={COLUNA_COMPARAR: "VAL_COM"})

    df_comp = pd.merge(sem_all, com_all, on=["Num", "Nome"], how="outer")
    df_comp = df_comp.sort_values("Num", ascending=True).reset_index(drop=True)

    # 3) Salvar Excel (tudo + aba comparativo)
    with pd.ExcelWriter(arquivo_excel, engine="openpyxl") as writer:
        df_sem.to_excel(writer, sheet_name="SEM_GV", index=False)            # TUDO
        df_com.to_excel(writer, sheet_name="COM_GV", index=False)            # TUDO
        df_comp.to_excel(writer, sheet_name="COMPARATIVO_TODOS", index=False)

    # 4) Gráfico no Excel (aba comparativo) com data labels e legenda embaixo
    wb = load_workbook(arquivo_excel)
    ws = wb["COMPARATIVO_TODOS"]
    add_excel_chart_comparativo(ws, titulo="Análise de Superação de Disjuntor")
    wb.save(arquivo_excel)

    # 5) PNG na mesma pasta, mas plotando apenas linhas != 0 + legenda embaixo
    plots_dir = pasta_saida / "plots"
    png_path = salvar_png_comparativo(df_comp, plots_dir, "analise_superacao_sem_vs_com.png", OFFSET_TEXTO)

    print(f"[OK] Excel: {arquivo_excel}")
    print(f"[OK] PNG:   {png_path}")


if __name__ == "__main__":
    main()
