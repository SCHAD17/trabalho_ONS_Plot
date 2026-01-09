import os
import json
import pandas as pd

# ============================================
# CONFIGURAÇÕES (PODE MUDAR AQUI)
# ============================================

# Pasta onde estão os arquivos de entrada (.csv)
PASTA_ENTRADA = "2026"          # Trocar por "2026", "casos", etc.

# Pasta onde será salvo o arquivo final
PASTA_SAIDA = "Caso_2026"     # Trocar

# Nome do arquivo único de saída (dentro da pasta de saída)
NOME_ARQUIVO_SAIDA = f"Casos_{PASTA_ENTRADA}.xlsx"

# Caminho do JSON com as barras desejadas
ARQUIVO_BARRAS_JSON = "barras.json"

# Índices das colunas desejadas (A, B, R, S, U, V, W, X, Y, AA, AB, AC, AG, AH)
COLUNAS_INDICES = [0, 1, 17, 18, 20, 21, 22, 23, 24, 26, 27, 28, 32, 33]

# Nomes padronizados para o arquivo de saída
NOMES_PADRAO = [
    "Numero Barra DE",              # A
    "Nome Barra DE",                # B
    "Numero Barra PARA",            # R
    "Nome Barra PARA",              # S
    "Circuito",                     # U
    "Fluxo [MW]",                   # V
    "Fluxo [Mvar]",                 # W
    "Fluxo [MVA]",                  # X
    "Fluxo [%]",                    # Y
    "Capac. Nominal [MVA]",         # AA
    "Capac. Emergencia [MVA]",      # AB
    "Capacidade Equipamento [MVA]", # AC
    "Perda Ativa [MW]",             # AG
    "Perda Reativa [Mvar]"          # AH
]

# Parâmetros de leitura do CSV
# Se o separador não for ';', troque o 'sep' (por exemplo '\t' para TAB)
CSV_SEP = ';'
CSV_DECIMAL = ','

# ============================================
# 1) Ler lista de barras do JSON
# ============================================

with open(ARQUIVO_BARRAS_JSON, "r", encoding="utf-8") as f:
    barras_de_desejadas = json.load(f)

barras_de_desejadas = [str(b) for b in barras_de_desejadas]
barras_norm = [b.strip().upper() for b in barras_de_desejadas]

print(f"Carregadas {len(barras_norm)} barras do arquivo {ARQUIVO_BARRAS_JSON}")

# ============================================
# 2) Preparar pastas
# ============================================

os.makedirs(PASTA_ENTRADA, exist_ok=True)
os.makedirs(PASTA_SAIDA, exist_ok=True)

arquivos = [
    f for f in os.listdir(PASTA_ENTRADA)
    if f.lower().endswith(".csv")
]

print(f"Encontrados {len(arquivos)} arquivos CSV na pasta '{PASTA_ENTRADA}'")

# Dicionário para guardar os dataframes de cada arquivo
abas_resultado = {}

# ============================================
# 3) Processar cada arquivo de entrada
# ============================================

for nome_arq in arquivos:
    caminho_entrada = os.path.join(PASTA_ENTRADA, nome_arq)
    print(f"\nProcessando: {caminho_entrada}")

    try:
        # Leitura do CSV no formato "Excel": separador ';' e decimal ','
        df = pd.read_csv(
            caminho_entrada,
            sep=CSV_SEP,
            decimal=CSV_DECIMAL,
            encoding="latin1"  # pode trocar para "utf-8" se precisar
        )

        # Verifica se há colunas suficientes
        if df.shape[1] <= max(COLUNAS_INDICES):
            print("  -> Arquivo com poucas colunas, pulando.")
            continue

        # Coluna B (índice 1) = Nome Barra DE (independe do título original)
        df["NOME_DE_norm"] = df.iloc[:, 1].astype(str).str.strip().str.upper()

        # Filtra linhas que tenham Nome Barra DE na lista
        df_filtrado = df[df["NOME_DE_norm"].isin(barras_norm)].copy()
        print(f"  -> Linhas filtradas: {len(df_filtrado)}")

        if df_filtrado.empty:
            print("  -> Nenhuma linha com essas barras, essa aba será ignorada.")
            continue

        # Seleciona colunas pela posição
        df_final = df_filtrado.iloc[:, COLUNAS_INDICES]

        # Aplica nomes padronizados
        df_final.columns = NOMES_PADRAO

        # Nome da aba = nome base do arquivo (sem extensão)
        nome_aba = os.path.splitext(nome_arq)[0]

        # Excel aceita no máximo 31 caracteres no nome da aba
        nome_aba = nome_aba[:31]

        abas_resultado[nome_aba] = df_final

    except Exception as e:
        print(f"  !! Erro ao processar {nome_arq}: {e}")

# ============================================
# 4) Gravar tudo em um único arquivo com várias abas
# ============================================

if not abas_resultado:
    print("\nNenhum arquivo gerou linhas filtradas. Nada para salvar.")
else:
    caminho_saida = os.path.join(PASTA_SAIDA, NOME_ARQUIVO_SAIDA)

    with pd.ExcelWriter(caminho_saida, engine="openpyxl") as writer:
        for nome_aba, df_res in abas_resultado.items():
            df_res.to_excel(writer, sheet_name=nome_aba, index=False)

    print(f"\nArquivo único gerado com {len(abas_resultado)} abas:")
    print(f"  -> {caminho_saida}")
