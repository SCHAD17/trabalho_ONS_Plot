import os
import json
import pandas as pd

# ============================================
# CONFIGURAÇÕES
# ============================================

# Pasta raiz onde estão os anos
PASTA_DADOS = "dados_entrada"

# Pasta onde todos os Excel filtrados serão gerados
PASTA_SAIDA = "Saida_Casos"

# JSON com as barras desejadas
ARQUIVO_BARRAS_JSON = "barras.json"

# Índices das colunas desejadas
COLUNAS_INDICES = [0, 1, 17, 18, 20, 21, 22, 23, 24, 26, 27, 28, 32, 33]

# Nome das colunas padronizadas
NOMES_PADRAO = [
    "Numero Barra DE",
    "Nome Barra DE",
    "Numero Barra PARA",
    "Nome Barra PARA",
    "Circuito",
    "Fluxo [MW]",
    "Fluxo [Mvar]",
    "Fluxo [MVA]",
    "Fluxo [%]",
    "Capac. Nominal [MVA]",
    "Capac. Emergencia [MVA]",
    "Capacidade Equipamento [MVA]",
    "Perda Ativa [MW]",
    "Perda Reativa [Mvar]"
]

# CSV costuma vir com separador ; e decimal ,
CSV_SEP = ';'
CSV_DECIMAL = ','

# ============================================
# 1) Ler lista de barras do JSON
# ============================================

with open(ARQUIVO_BARRAS_JSON, "r", encoding="utf-8") as f:
    barras_de_desejadas = json.load(f)

barras_norm = [str(b).strip().upper() for b in barras_de_desejadas]

print(f"✔ Barras carregadas do JSON: {len(barras_norm)}")

# ============================================
# 2) Criar pasta de saída
# ============================================

os.makedirs(PASTA_SAIDA, exist_ok=True)

# ============================================
# 3) Percorrer todas as pastas dentro de dados_entrada/
# ============================================

subpastas = sorted([
    p for p in os.listdir(PASTA_DADOS)
    if os.path.isdir(os.path.join(PASTA_DADOS, p))
])

print(f"\n🔍 Subpastas encontradas em '{PASTA_DADOS}':")
for p in subpastas:
    print("  →", p)

# ============================================
# 4) Processar cada ano (cada subpasta)
# ============================================

for pasta_ano in subpastas:

    caminho_ano = os.path.join(PASTA_DADOS, pasta_ano)
    print(f"\n=========================================")
    print(f"📁 Processando ano: {pasta_ano}")
    print("=========================================")

    # Buscar arquivos CSV dentro da pasta específica do ano
    arquivos = [
        f for f in os.listdir(caminho_ano)
        if f.lower().endswith(".csv")
    ]

    print(f"  → {len(arquivos)} arquivos CSV encontrados.")

    abas_resultado = {}

    # Processar cada caso CSV
    for nome_arq in arquivos:

        caminho_csv = os.path.join(caminho_ano, nome_arq)
        print(f"     - Lendo: {nome_arq}")

        try:
            df = pd.read_csv(
                caminho_csv,
                sep=CSV_SEP,
                decimal=CSV_DECIMAL,
                encoding="latin1"
            )

            if df.shape[1] <= max(COLUNAS_INDICES):
                print("       !! Arquivo com poucas colunas → ignorado")
                continue

            df["BARRA_DE_NORM"] = df.iloc[:, 1].astype(str).str.strip().str.upper()

            df_filtrado = df[df["BARRA_DE_NORM"].isin(barras_norm)].copy()

            if df_filtrado.empty:
                print("       !! Nenhuma barra relevante encontrada.")
                continue

            df_final = df_filtrado.iloc[:, COLUNAS_INDICES]
            df_final.columns = NOMES_PADRAO

            nome_aba = os.path.splitext(nome_arq)[0][:31]  # máximo Excel
            abas_resultado[nome_aba] = df_final

            print(f"       ✔ Linhas filtradas: {len(df_final)}")

        except Exception as e:
            print(f"       ERRO ao processar {nome_arq}: {e}")

    # ============================================
    # 5) Salvar arquivo Excel do ano
    # ============================================

    if abas_resultado:
        caminho_saida_excel = os.path.join(
            PASTA_SAIDA,
            f"Casos_{pasta_ano}.xlsx"
        )

        with pd.ExcelWriter(caminho_saida_excel, engine="openpyxl") as writer:
            for nome_aba, df_res in abas_resultado.items():
                df_res.to_excel(writer, sheet_name=nome_aba, index=False)

        print(f"📘 Arquivo gerado: {caminho_saida_excel}")
    else:
        print(f"⚠ Nenhum dado filtrado no ano {pasta_ano} — nada salvo.")

print("\n✔ PROCESSAMENTO FINALIZADO!")
