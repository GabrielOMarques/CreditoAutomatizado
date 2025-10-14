from openpyxl import load_workbook
from math import floor
import logging

# Configurando o Logging
logging.basicConfig(
    level=logging.INFO,  # nível mínimo de log
    format='%(asctime)s - %(levelname)s - %(message)s'  # formato da mensagem
)

# Nenhum limite deverá passar de R$50 mil.
limite_maximo = 50000

# Se o cliente tiver score menor que 300, o limite máximo que ele poderá chegar é de R$2.000
max_limite_score_baixo = 2000

# Se o cliente tiver o score > 900 e notas no prazo > 95%, o limite mínimo será de R$10.000
min_limite = 10000


# Ajustando o limite com base na regra de negocio
def ajustes_limite(limite, media_atraso, percentual_prazo):
    
    try:
        if media_atraso > 60:
            limite = limite - (limite * 0.2)
            
        elif 30 < media_atraso <= 60:
            limite = limite - (limite * 0.1)

        if percentual_prazo > 90:
            limite = limite + (limite * 0.1)

        elif percentual_prazo < 60:
            limite = limite - (limite * 0.15)
            
        return limite
    
    except Exception as error:
        logging.info(f'Erro ao realizar o ajuste do limite: {error}')
        

# Definindo o limite sugerido
def limite_sugerido(faturamento, score):

    try:
        if score and faturamento:

            if 0 <= score < 300:
                fator =  0.05
            elif 300 <= score < 500:
                fator = 0.10
            elif 500 <= score < 700:
                fator = 0.15
            elif 700 <= score < 900:
                fator = 0.20
            elif 900 <= score <= 1000:
                fator = 0.25

        limite = floor(faturamento * fator)

        return floor(limite)
    
    except Exception as error:

        logging.error(
            f'Erro ao calcular o limite: {error}',
            f'faturamento: {faturamento}',
            f'score:{score}'
            )
        
        return None

# Inicio do projeto

# Loop para fazer com cada linha do excel
wb = load_workbook('base_credito.xlsx')
sheet = wb.active

# Para cada cliente no range do maximo de linha do excel
for linha_num in range(2, sheet.max_row + 1):

    # Pegando os valores das celulas de cada linha
    valores = [celula.value for celula in sheet[linha_num]]

    if not all([valores[2], valores[3], valores[4], valores[5]]):
        logging.warning(f'O cliente {valores[0]} não possuí todos os parâmetros para o calculo de crédito')
        continue
    
    else:
        logging.info(f'Iniciando o processo do cliente {valores[0]}')

        # Recalculando o novo limite de crédito
        new_credit = ajustes_limite(limite_sugerido(valores[2], valores[3]), int(valores[4]), int(valores[5]))

        # Se o cliente tiver score menor que 300, o limite máximo que ele poderá chegar é de R$2.000
        if valores[3] < 300:
            if new_credit > max_limite_score_baixo:
                new_credit = max_limite_score_baixo

        # Se o cliente tiver o score > 900 e notas no prazo > 95%, o limite mínimo será de R$10.000
        if valores[3] > 900 and valores[5] > 95:
            if new_credit < min_limite:
                new_credit = min_limite

        # Nenhum limite deverá passar de R$50 mil.
        if new_credit > limite_maximo:
            new_credit = limite_maximo

        # Adicionando o novo limite ao arquivo excel
        sheet.cell(row=linha_num, column=7, value=new_credit)

        # Logs de conclusão
        logging.info(f'Novo crédito: {new_credit}')
        logging.info(f'Cliente {valores[0]} processado com sucesso!')


# Salvando a planilha atualizada
wb.save('base_credito.xlsx')
logging.info('Processamento concluído com sucesso! ')

