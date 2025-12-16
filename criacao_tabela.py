from pathlib import Path
from openpyxl import load_workbook
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.utils import get_column_letter
import pandas as pd
import json

ARQUIVO_CAMINHO = Path(input(r"Qual seria o caminho (pasta onde está o arquivo de origem): ").strip())
NOME_ORIGEM = input("Nome do arquivo (sem extensão, ex.: Planilha): ").strip()
NOME_DO_ARQUIVO = input("Nome para ser salvo (sem extensão, ex.: Tabela): ").strip()
ARQUIVO_SAIDA = Path(input(r"Onde deve ser salvo (pasta de saída): ").strip())
arquivo_origem = ARQUIVO_CAMINHO/ f"{NOME_ORIGEM}.xlsx"   
ARQUIVO_FINAL_xlsx = ARQUIVO_SAIDA / f"{NOME_DO_ARQUIVO}.xlsx" 
ARQUIVO_FINAL_json = ARQUIVO_SAIDA / f"{NOME_DO_ARQUIVO}_biblioteca_eventos.json"
if not arquivo_origem.exists():
    raise FileNotFoundError(f"Arquivo '{arquivo_origem}' não encontrado.")
ARQUIVO_SAIDA.mkdir(parents=True, exist_ok=True)
df = pd.read_excel(arquivo_origem, engine="openpyxl")
col_evento = "Evento"
if col_evento not in df.columns:
    raise KeyError(f"Coluna '{col_evento}' não encontrada em '{arquivo_origem.name}'.")
biblioteca = {}
for evento in df[col_evento].dropna():
    partes = str(evento).split(":", 1)
    if len(partes) == 2:
        pais = partes[0].strip()
        descricao = partes[1].strip()
    else:
        pais = "Desconhecido"
        descricao = partes[0].strip()
    biblioteca.setdefault(pais, []).append(descricao)
with open(ARQUIVO_FINAL_json, "w", encoding="utf-8") as f:
    json.dump(biblioteca, f, ensure_ascii=False, indent=4)
with pd.ExcelWriter(ARQUIVO_FINAL_xlsx, engine="openpyxl") as writer:
    df.to_excel(writer, sheet_name="Dados", index=False)
wb = load_workbook(ARQUIVO_FINAL_xlsx)
ws = wb["Dados"]
max_row = ws.max_row
max_col = ws.max_column
inicio = "A1"
fim = f"{get_column_letter(max_col)}{max_row}"
tabela = Table(displayName="tblDados", ref=f"{inicio}:{fim}")
estilo = TableStyleInfo(name="TableStyleMedium9", showFirstColumn=False, showLastColumn=False, showRowStripes=True, showColumnStripes=False)
tabela.tableStyleInfo = estilo
ws.add_table(tabela)
ws.freeze_panes = "A2"
ws.auto_filter.ref = f"{inicio}:{fim}"
for i, cell in enumerate(ws[1], start=1):
    header = str(cell.value) if cell.value is not None else ""
    width = max(12, min(50, len(header) + 5))
    ws.column_dimensions[get_column_letter(i)].width = width
wb.save(ARQUIVO_FINAL_xlsx)
print("Concluído")