from pathlib import Path
import pandas as pd

ARQUIVO_EXCEL = Path(r"C:\Users\usuario\OneDrive - INFOGLOBO\caminho_da_pasta_ate_o_arquivo\Planilha.xlsx")
SAIDA_DIR = Path(r"C:\Users\usuario\OneDrive - INFOGLOBO\Documentos\Pasta\Pasta2\Pasta3")          
if not ARQUIVO_EXCEL.exists():
    raise FileNotFoundError(f"Arquivo '{ARQUIVO_EXCEL}' não encontrado.")
SAIDA_DIR.mkdir(parents=True, exist_ok=True)
df = pd.read_excel(ARQUIVO_EXCEL, engine="openpyxl")
COL_PAIS = "País/Região"
if COL_PAIS not in df.columns:
    raise KeyError(f"Coluna '{COL_PAIS}' não encontrada no Excel.")
df[COL_PAIS] = df[COL_PAIS].astype(str)
usuario = input("Digite o ID do País (ex.: 283) ou o nome (ex.: Brasil): ").strip()
if not usuario:
    print("Entrada vazia. Encerrando.")
    raise SystemExit(0)
if usuario.isdigit():
    tabela = df[df[COL_PAIS] == usuario] 
    nome_arquivo = f"{usuario}.xlsx"
else:
    pais_nome_col = "pais_nome"
    df[pais_nome_col] = (df["Evento"].astype(str).str.extract(r"^([^:]+):", expand=False).str.strip())
    tabela = df[df[pais_nome_col].str.contains(usuario, case=False, na=False) | df[COL_PAIS].str.contains(usuario, case=False, na=False)]
    nome_arquivo = f"{usuario.replace(' ', '_')}.xlsx"
if tabela.empty:
    print("Nenhum registro encontrado para o critério informado.")
    raise SystemExit(0)
arquivo_saida = SAIDA_DIR / nome_arquivo
tabela.to_excel(arquivo_saida, index=False)
print(f"Arquivo salvo em: {arquivo_saida.resolve()}")
