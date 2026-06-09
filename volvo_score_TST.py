"""
Script de Extração de Scores de Motoristas - API Volvo Trucks.

Este script realiza a extração diária das notas de desempenho (scores) dos 
motoristas via API da Volvo. Ele possui uma trava de segurança baseada na data
para evitar duplicidade, concatena os novos registros com o histórico contido
no arquivo existente e salva o resultado final formatado como tabela do Excel.
"""

import os
import sys
import requests
import pandas as pd

from datetime import datetime, timedelta
from openpyxl import load_workbook
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.utils import get_column_letter

# --- CONFIGURAÇÕES DE ENDEREÇO E AUTENTICAÇÃO ---
URL_BASE = "https://api.volvotrucks.com/score/scores"
HEADERS = {
    "accept": "_________________________-",
    "authorization": "_______________________"
}

# --- CÁLCULO DO PERÍODO DE REFERÊNCIA (D-1) ---
ontem = (datetime.now() - timedelta(days=1)).strftime("%Y-%m-%d")
hoje = datetime.now().strftime("%Y-%m-%d")

# --- CONFIGURAÇÕES DE ARMAZENAMENTO DOS ARQUIVOS ---
NOME_ARQUIVO = "SCORE_DRIVERS_TST.xlsx"
CAMINHO_SHAREPOINT = r"C:\Users\regis.zaparollo\Cocal\CTT-ANALISTAS - APIs_CANAVIEIROS\SCORE_DRIVERS_TST.xlsx"


# --- CHECK DE DUPLICIDADE: VALIDA SE OS DADOS DE ONTEM JÁ FORAM EXTRAÍDOS ---
if os.path.exists(CAMINHO_SHAREPOINT):
    df_antigo = pd.read_excel(CAMINHO_SHAREPOINT)
    # Se a coluna 'Data' existir e já contiver a data de ontem, aborta a execução
    if "Data" in df_antigo.columns and ontem in df_antigo["Data"].astype(str).values:
        print(f"Já existem dados de {ontem}.")
        sys.exit()
else:
    # Se o arquivo não existir, inicia um DataFrame vazio para o histórico
    df_antigo = pd.DataFrame()

print(f"Iniciando extração... (Data ref: {ontem})")

# --- VARIÁVEIS DE CONTROLE DE PAGINAÇÃO E ARMAZENAMENTO ---
more_data_available = True
last_driver_id = ""
lista_motoristas = []

# --- LOOP PRINCIPAL DE CONSUMO DA API ---
while more_data_available:
    # Parâmetros com a janela de tempo de 24h (D-1) e tipo de ID por PIN
    params = {
        "starttime": ontem,
        "stoptime": hoje,
        "driverIdType": "pin"
    }

    # Se houver um cursor de paginação ativo, adiciona-o aos parâmetros
    if last_driver_id:
        params["lastDriverId"] = last_driver_id

    response = requests.get(URL_BASE, headers=HEADERS, params=params)

    # Validação do status de retorno da API
    if response.status_code != 200:
        print(f"Erro {response.status_code}: {response.text}")
        break

    # Parse do JSON de resposta
    dados_json = response.json()
    vu_response = dados_json.get("vuScoreResponse", {})
    drivers = vu_response.get("drivers", [])

    # --- PROCESSAMENTO E MAREHAMENTO DOS SCORES DOS MOTORISTAS ---
    for driver in drivers:
        scores = driver.get("scores", {})

        # Bloco Try/Except estruturado para capturar o ID aninhado de forma segura
        try:
            driver_id = driver["driverId"]["oemDriverIdentification"]["oemDriverIdentification"]
        except:
            driver_id = "N/A"

        # Constrói o dicionário mapeando cada indicador de telemetria
        lista_motoristas.append({
            "Data": ontem,
            "Motorista_ID": driver_id,
            "Nota_Total": scores.get("total", 0),
            "Antecipacao": scores.get("anticipation", 0),
            "Frenagem": scores.get("braking", 0),
            "Inercia": scores.get("coasting", 0),
            "Uso_Motor_Caixa": scores.get("engineAndGearUtilization", 0),
            "Dentro_Economica": scores.get("withinEconomy", 0),
            "Acima_Economica": scores.get("aboveEconomy", 0),
            "Controle_Cruzeiro": scores.get("cruiseControl", 0),
            "Excesso_Velocidade": scores.get("overspeed", 0),
            "Marcha_Lenta": scores.get("idling", 0)
        })

    # Verifica se a API sinaliza a existência de mais registros/páginas
    more_data_available = vu_response.get("moreDataAvailable", False)

    # Captura o ID do último motorista processado para servir como próximo cursor
    if more_data_available and drivers:
        last_driver_id = drivers[-1]["driverId"]["oemDriverIdentification"]["oemDriverIdentification"]
        print(f"➔ Próxima página: {last_driver_id}")
    else:
        more_data_available = False


# --- CONSOLIDAÇÃO DO HISTÓRICO E GERAÇÃO DOS ARQUIVOS ---
if lista_motoristas:
    # Converte os novos dados coletados em DataFrame
    df_novo = pd.DataFrame(lista_motoristas)

    # Une os dados antigos (histórico) com os novos dados de forma incremental
    if not df_antigo.empty:
        df_final = pd.concat([df_antigo, df_novo], ignore_index=True)
    else:
        df_final = df_novo

    # Gravações iniciais do arquivo em formato bruto
    df_final.to_excel(NOME_ARQUIVO, index=False)
    df_final.to_excel(CAMINHO_SHAREPOINT, index=False)

    # --- FORMATAÇÃO VISUAL DO EXCEL NO SHAREPOINT (OPENPYXL) ---
    wb = load_workbook(CAMINHO_SHAREPOINT)
    ws = wb.active

    # Define dinamicamente o intervalo que abrange toda a tabela histórica atualizada
    max_col_letra = get_column_letter(ws.max_column)
    area_tabela = f"A1:{max_col_letra}{ws.max_row}"

    # Cria o objeto de Tabela nativa do Excel
    tabela = Table(displayName="HistoricoVolvo", ref=area_tabela)

    # Define o estilo visual da tabela (Estilo Médio 9)
    estilo = TableStyleInfo(
        name="TableStyleMedium9",
        showFirstColumn=False,
        showLastColumn=False,
        showRowStripes=True,
        showColumnStripes=False
    )

    # Limpa definições antigas de tabelas para evitar sobreposição ou arquivos corrompidos
    if ws._tables:
        ws._tables.clear()

    # Aplica o estilo na tabela, adiciona-a à planilha e salva o arquivo final
    tabela.tableStyleInfo = estilo
    ws.add_table(tabela)

    wb.save(CAMINHO_SHAREPOINT)

    print(f"Concluído! {len(lista_motoristas)} salvo no SharePoint.")
else:
    print("Nenhum dado retornado pela API")