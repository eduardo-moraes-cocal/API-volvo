"""
Script de Integração e Extração de Dados de Motoristas - API Volvo Trucks.

Este script realiza o consumo paginado da API da Volvo Trucks para extrair
informações de motoristas (PIN e USB), formata os dados em um DataFrame Pandas,
salva o resultado localmente e em uma pasta sincronizada do SharePoint, e
aplica uma formatação de tabela nativa do Excel no arquivo final.
"""

import requests
import pandas as pd

from openpyxl import load_workbook
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.utils import get_column_letter

# --- CONFIGURAÇÕES DE ENDEREÇO E AUTENTICAÇÃO ---
URL_BASE = "https://api.volvotrucks.com/driver/drivers"
HEADERS = {
    "accept": "______________________",
    "authorization": "___________________"
}

# --- CONFIGURAÇÕES DE ARMAZENAMENTO DOS ARQUIVOS ---
NOME_ARQUIVO = "BASE_MOTORISTAS_TST_TST.xlsx"
CAMINHO_SHAREPOINT = r"C:\Users\regis.zaparollo\Cocal\CTT-ANALISTAS - APIs_CANAVIEIROS\BASE_MOTORISTAS_TST.xlsx"

# --- VARIÁVEIS DE CONTROLE DE PAGINAÇÃO E ARMAZENAMENTO ---
more_data_available = True  # Flag que indica se há mais páginas para buscar
last_driver_id = ""         # Cursor para controle da paginação (ID do último motorista)
lista_motoristas = []       # Armazena os dicionários com os dados tratados
pagina_atual = 1            # Contador visual de páginas processadas

print("Extraindo o bichão...")

# --- LOOP PRINCIPAL DE CONSUMO DA API (PAGINAÇÃO) ---
while more_data_available:
    # Definição dos parâmetros da requisição. O tipo padrão é 'pin'
    params = {"driverIdType": "pin"}

    # Se não for a primeira página, adiciona o ID de controle do cursor (lastDriverId)
    if last_driver_id:
        params["lastDriverId"] = last_driver_id

    print(f"➔ Requisitando página {pagina_atual}... (Cursor atual: '{last_driver_id}')")

    # Realiza a chamada GET para a API
    response = requests.get(URL_BASE, headers=HEADERS, params=params)

    # Validação do status de retorno da API
    if response.status_code != 200:
        print(f"Erro {response.status_code}: {response.text}")
        break

    # Parse do JSON de resposta
    dados_json = response.json()
    driver_response = dados_json.get("driverResponse", {})
    drivers = driver_response.get("drivers", [])

    # Se a API retornar uma lista vazia, interrompe o loop
    if not drivers:
        print("Lista vazia. Encerrando busca.")
        break

    # --- PROCESSAMENTO E TRATAMENTO DOS DADOS DOS MOTORISTAS ---
    for driver in drivers:
        contato = driver.get("contactInfo", {})

        pin_id = ""
        usb_id = ""

        # Varre as identificações para separar os tipos 'pin' e 'USB'
        for ident in driver.get("oemDriverIdentifications", []):
            if ident.get("idType") == "pin":
                pin_id = ident.get("oemDriverIdentification", "")
            elif ident.get("idType") == "USB":
                usb_id = ident.get("oemDriverIdentification", "")

        # Estrutura o dicionário com os campos limpos e adiciona à lista consolidada
        lista_motoristas.append({
            "Nome": driver.get("firstName", ""),
            "Sobrenome": driver.get("lastName", ""),
            "Telefone": contato.get("phone", ""),
            "Email": contato.get("email", ""),
            "ID_PIN": pin_id,
            "ID_USB": usb_id
        })

    # Atualiza a flag de paginação com base no retorno da API
    more_data_available = dados_json.get("moreDataAvailable", False)

    # --- LÓGICA DE DEFINIÇÃO DO PRÓXIMO CURSOR (PAGINAÇÃO) ---
    if more_data_available:
        ultimo_motorista = drivers[-1]
        identificacoes = ultimo_motorista.get("oemDriverIdentifications", [])

        proximo_id = ""

        # Tenta capturar prioritariamente o ID do tipo 'pin' para o próximo cursor
        for ident in identificacoes:
            if ident.get("idType") == "pin":
                proximo_id = ident.get("oemDriverIdentification", "")
                break

        # Se não encontrar 'pin', tenta capturar o ID do tipo 'USB'
        if not proximo_id:
            for ident in identificacoes:
                if ident.get("idType") == "USB":
                    proximo_id = ident.get("oemDriverIdentification", "")
                    break

        # Validação de segurança: evita loops infinitos se o ID falhar ou se repetir
        if not proximo_id or proximo_id == last_driver_id:
            print("Cursor inválido")
            more_data_available = False
        else:
            last_driver_id = proximo_id
            pagina_atual += 1
    else:
        more_data_available = False


# --- GERAÇÃO DOS ARQUIVOS E FORMATAÇÃO ---
if lista_motoristas:
    # Cria o DataFrame com a lista consolidada
    df_novo = pd.DataFrame(lista_motoristas)

    # Exportações iniciais em formato Excel bruto
    df_novo.to_excel(NOME_ARQUIVO, index=False)
    df_novo.to_excel(CAMINHO_SHAREPOINT, index=False)

    # --- FORMATAÇÃO VISUAL DO EXCEL NO SHAREPOINT (OPENPYXL) ---
    wb = load_workbook(CAMINHO_SHAREPOINT)
    ws = wb.active

    # Dinamiza a captura do range preenchido (ex: "A1:F150")
    max_col_letra = get_column_letter(ws.max_column)
    area_tabela = f"A1:{max_col_letra}{ws.max_row}"

    # Cria o objeto de Tabela nativa do Excel
    tabela = Table(displayName="TabelaMotoristas", ref=area_tabela)

    # Define o estilo visual da tabela (Estilo Médio 14, linhas alternadas)
    estilo = TableStyleInfo(
        name="TableStyleMedium14",
        showFirstColumn=False,
        showLastColumn=False,
        showRowStripes=True,
        showColumnStripes=False
    )

    tabela.tableStyleInfo = estilo

    # Limpa tabelas existentes na planilha para evitar conflitos/erros de sobreposição
    if ws._tables:
        ws._tables.clear()

    # Aplica a tabela formatada e salva o arquivo final
    ws.add_table(tabela)
    wb.save(CAMINHO_SHAREPOINT)

    print(f"\nConcluído! {len(lista_motoristas)} motoristas salvos no SharePoint e local.")
else:
    print("\nNenhum dado foi extraído para salvar.")