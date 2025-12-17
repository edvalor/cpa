from pathlib import Path
import pandas as pd

# ===== CONFIGURAÇÕES =====
ARQUIVO_EXCEL = Path(r"C:\Users\hpsilva\OneDrive - INFOGLOBO\Documentos\Projetos\Captação\manipulação das planilhas\TABELACALENDARIO.xlsx")
SAIDA_DIR = ARQUIVO_EXCEL.parent

COL_PAIS = "País"
COL_EVENTO = "Evento"

# ========================

df = pd.read_excel(ARQUIVO_EXCEL, engine="openpyxl")
df[COL_PAIS] = df[COL_PAIS].astype(str)
df[COL_EVENTO] = df[COL_EVENTO].astype(str)


def perguntar_sim_nao(pergunta):
    return input(pergunta).strip().upper() == "S"


while True:  # ========= 0.1ª ETAPA – LOOP =========
    selecao_final = []

    # ========= 1ª ETAPA – PAÍSES =========
    paises_escolhidos = []

    while True:
        pais = input("\nDigite o país: ").strip()
        if pais:
            paises_escolhidos.append(pais)

        if not perguntar_sim_nao("Deseja adicionar um país? (S/N): "):
            break

    # ========= 2ª ETAPA – EVENTOS =========
    for pais in paises_escolhidos:
        df_pais = df[df[COL_PAIS].str.contains(pais, case=False, na=False)]

        if df_pais.empty:
            print(f"\nNenhum evento encontrado para {pais}")
            continue

        eventos_disponiveis = df_pais[COL_EVENTO].unique()

        print(f"\nEventos disponíveis para {pais}:")
        for e in eventos_disponiveis:
            print("-", e)

        while True: # ========= 0.2ª ETAPA – LOOP =========
            evento = input("\nDigite o evento desejado: ").strip()
            if evento not in eventos_disponiveis:
                print("Evento não encontrado, tente novamente.")
                continue

            # ========= 3ª ETAPA – GRAU =========
            grau = input("Informe o grau de importância: ").strip()

            # ========= 4ª ETAPA – HORA =========
            hora = input("Informe a hora do evento (HH:MM): ").strip()

            linhas_evento = df_pais[df_pais[COL_EVENTO] == evento].copy()

            linhas_evento["Grau"] = grau
            linhas_evento["Hora"] = hora

            selecao_final.append(linhas_evento)

            if not perguntar_sim_nao("Deseja procurar outro evento deste país? (S/N): "):
                break

    # ========= 5ª ETAPA – SALVAR =========
    if selecao_final:
        resultado_df = pd.concat(selecao_final, ignore_index=True)
        nome_saida = "Resultado.xlsx"
        caminho_saida = SAIDA_DIR / nome_saida

        resultado_df.to_excel(caminho_saida, index=False)
        print(f"\nArquivo salvo em: {caminho_saida}")
    else:
        print("\nNenhum dado foi selecionado.")

    # ========= 6ª ETAPA – REPETIR =========
    if not perguntar_sim_nao("\nDeseja fazer novamente uma coleta da planilha? (S/N): "):
        print("Encerrando o script.")
        break