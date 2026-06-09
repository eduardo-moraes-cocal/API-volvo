"""
Script de Extração de Dados da Frota de Veículos - API Volvo Trucks.

Este script realiza o consumo paginado do endpoint de veículos da Volvo Trucks.
A paginação utiliza o VIN (Vehicle Identification Number) do último veículo 
retornado como cursor (lastVin). Os dados coletados são estruturados em um
DataFrame, exportados localmente e para o SharePoint, recebendo uma tabela 
formatada via openpyxl.
"""

import requests
import pandas as pd

from openpyxl import load_workbook
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.utils import get_column_letter

# --- CONFIGURAÇÕES DE ENDEREÇO E AUTENTICAÇÃO ---
URL_BASE = "https://api.volvotrucks.com/vehicle/vehicles"
HEADERS = {
    "accept": "_____________________",
    "authorization": "____________________"
}

# --- CONFIGURAÇÕES DE ARMAZENAMENTO DOS ARQUIVOS ---
NOME_ARQUIVO = "BASE_VEICULOS_TST.xlsx"
CAMINHO_SHAREPOINT = r"C:\Users\regis.zaparollo\Cocal\CTT-ANALISTAS - APIs_CANAVIEIROS\BASE_VEICULOS_TST.xlsx"

# --- VARIÁVEIS DE CONTROLE DE PAGINAÇÃO E ARMAZENAMENTO ---
more_data_available = True  # Indica se há mais páginas com veículos para buscar
last_vin = ""               # Cursor de paginação baseado no VIN do último veículo
lista_veiculos = []         # Lista que armazenará os dicionários com os dados limpos
pagina_atual = 1            # Contador de páginas para o log do terminal

print("Extraindo...")

# --- LOOP PRINCIPAL DE CONSUMO DA API (PAGINAÇÃO POR VIN) ---
while more_data_available:
    params = {}

    # Se não for a primeira página, injeta o VIN de controle no parâmetro 'lastVin'
    if last_vin:
        params["lastVin"] = last_vin

    print(f"➔ Requisitando página {pagina_atual}...")

    # Realiza a chamada GET para o endpoint de veículos
    response = requests.get(URL_BASE, headers=HEADERS, params=params)

    # Validação do status de retorno da API
    if response.status_code != 200:
        print(f"Erro {response.status_code}: {response.text}")
        break

    # Parse do JSON de resposta
    dados_json = response.json()
    vehicle_response = dados_json.get("vehicleResponse", {})
    vehicles = vehicle_response.get("vehicles", [])

    # Se a lista vier vazia, interrompe a paginação imediatamente
    if not vehicles:
        print("Lista vazia.")
        break

    # --- PROCESSAMENTO E EXTRAÇÃO DAS PROPRIEDADES DOS VEÍCULOS ---
    for veiculo in vehicles:
        # A data de produção vem aninhada como objeto; extrai o ano com fallback
        prod_date = veiculo.get("productionDate", {})
        ano_fabricacao = prod_date.get("year", "N/A")

        # Mapeia as chaves da API para as colunas em português do relatório
        lista_veiculos.append({
            "VIN_Chassi": veiculo.get("vin", ""),
            "Identificacao_Frota": veiculo.get("customerVehicleName", ""),
            "Marca": veiculo.get("brand", ""),
            "Modelo": veiculo.get("model", ""),
            "Tipo": veiculo.get("type", ""),
            "Nivel_Emissao": veiculo.get("emissionLevel", ""),
            "Ano_Fabricacao": ano_fabricacao
        })

    # Atualiza o status da paginação com base no indicador fornecido pelo JSON
    more_data_available = dados_json.get("moreDataAvailable", False)

    # --- LÓGICA DE DEFINIÇÃO DO PRÓXIMO CURSOR (VIN) ---
    if more_data_available:
        # Obtém o VIN do último veículo da lista atual
        ultimo_vin = vehicles[-1].get("vin", "")

        # Evita loops infinitos caso o VIN seja nulo ou idêntico ao anterior
        if not ultimo_vin or ultimo_vin == last_vin:
            print("VIN inválido.")
            more_data_available = False
        else:
            last_vin = ultimo_vin
            pagina_atual += 1
    else:
        more_data_available = False


# --- SALVAMENTO DOS ARQUIVOS E ESTILIZAÇÃO NO EXCEL ---
if lista_veiculos:
    # Transforma a lista de dicionários consolidada em um DataFrame do Pandas
    df_novo = pd.DataFrame(lista_veiculos)

    # Exportações em formato Excel puro (sobrescrevendo os arquivos antigos)
    df_novo.to_excel(NOME_ARQUIVO, index=False)
    df_novo.to_excel(CAMINHO_SHAREPOINT, index=False)

    # --- FORMATAÇÃO VISUAL DA PLANILHA NO SHAREPOINT (OPENPYXL) ---
    wb = load_workbook(CAMINHO_SHAREPOINT)
    ws = wb.active

    # Captura a última coluna preenchida de forma dinâmica e define o range do Excel
    max_col_letra = get_column_letter(ws.max_column)
    area_tabela = f"A1:{max_col_letra}{ws.max_row}"

    # Instancia uma tabela nativa do Excel para o range selecionado
    tabela = Table(displayName="TabelaVeiculos", ref=area_tabela)

    # Define as propriedades de design (Estilo Médio 14 com linhas zebradas)
    estilo = TableStyleInfo(
        name="TableStyleMedium14",
        showFirstColumn=False,
        showLastColumn=False,
        showRowStripes=True,
        showColumnStripes=False
    )

    # Limpa definições de tabelas pré-existentes na planilha para evitar erros
    if ws._tables:
        ws._tables.clear()

    # Associa as regras de estilo à tabela, aplica-a na planilha ativa e salva
    tabela.tableStyleInfo = estilo
    ws.add_table(tabela)

    wb.save(CAMINHO_SHAREPOINT)

    print(f"\nBase extraída! {len(lista_veiculos)} canavieiros salvos no SharePoint.")
else:
    print("\nNenhum dado retornado pela API da Volvo.")