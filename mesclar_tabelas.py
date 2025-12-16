import os
import pandas as pd

pasta = r"C:\Users\usuario\OneDrive - INFOGLOBO\caminho_da_pasta_ate_o_arquivo"
arquivos = [os.path.join(pasta, arquivo) for arquivo in os.listdir(pasta)]
tabela_final = pd.DataFrame()
for arquivo in arquivos:
    try:
        df = pd.read_excel(arquivo)
    except:
        df = pd.read_excel(arquivo)
    tabela_final = pd.concat([tabela_final, df], ignore_index=True)
tabela_final.to_excel(
    r"C:\Users\usuario\OneDrive - INFOGLOBO\caminho_da_pasta_ate_o_arquivo\arquivo.xlsx",index=False)