import os
import pdb
import shutil
import calendar
import openpyxl
import pandas as pd
from dateutil.relativedelta import relativedelta

from src import utils
from src.constants import (
    PATH_SAIDA_DECLARACOES,
    PATH_TEMPLATE_DECLARACOES,
    AGENTES_MAPPING, 
    PATRIMONIO_LIQUIDO_AJUSTADO, 
    ORDEM_ALFABETO, 
    INDEX_DECLARACAO_MAPPING
    )


def criar_arquivos_base(evento:int):
    path_saida = os.path.join(PATH_SAIDA_DECLARACOES, str(evento))

    if os.path.exists(path_saida):
        # excluir = input('A pasta ja existe, deseja excluí-la? [1-Sim, 2-Não]')

        excluir = '1'
        if excluir.strip() == '1':
            shutil.rmtree(path_saida)

    os.makedirs(path_saida)

    path_planilhas = {}
    for file in ['declaracao-contrapartes-base.xlsx','declaracao-portfolio-base.xlsx']:
        pathSrc = os.path.join(PATH_TEMPLATE_DECLARACOES,file)
        pathDest = os.path.join(path_saida,file.replace('-base',''))

        path_planilhas[file.split('-')[1]] = pathDest

        shutil.copyfile(pathSrc, pathDest)

        workbook = openpyxl.load_workbook(pathDest)

        for sigla_agente in set(AGENTES_MAPPING.values()):
            sheet_base = workbook['SIGLA AGENTE A']
            sheet_A = workbook.copy_worksheet(sheet_base)
            sheet_A.title = sigla_agente

            if sigla_agente in PATRIMONIO_LIQUIDO_AJUSTADO:
                sheet_A['C1'] = PATRIMONIO_LIQUIDO_AJUSTADO[sigla_agente]

        workbook.remove(sheet_base)
        workbook.save(pathDest)

    return path_planilhas

def preencher_contrapartes(carteira_agente:pd.DataFrame, sigla_agente:str,meses:list,path_excel:str):

    workbook = openpyxl.load_workbook(path_excel)

    if sigla_agente in workbook:
        sheet_A = workbook[sigla_agente]
    else:
        sheet_base = workbook['SIGLA AGENTE A']
        sheet_A = workbook.copy_worksheet(sheet_base)
        sheet_A.title = sigla_agente

    carteira_m_plus_3 = carteira_agente[carteira_agente['mes_ref'].isin(meses[:3])]
    carteira_soma_m_plus_3 = carteira_m_plus_3.groupby(['CNPJ_agente','Nome Empresarial do Agente'])['exposicao'].sum().reset_index()
    maiores_exposicoes = carteira_soma_m_plus_3.nlargest(5, 'exposicao')
    df_dados_contrapartes = maiores_exposicoes[maiores_exposicoes['exposicao'] > 0]

    df_dados_contrapartes = df_dados_contrapartes.reset_index()
    for idx, row in df_dados_contrapartes.iterrows():
        cnpj = str(int(row['CNPJ_agente'])).zfill(14)
        sheet_A[f'B{3+idx}'] = '{}.{}.{}/{}-{}'.format(cnpj[:2], cnpj[2:5], cnpj[5:8], cnpj[8:12], cnpj[12:14])
        # sheet_A[f'B{3+idx}'] = row['Sigla do Agente']
        sheet_A[f'C{3+idx}'] = row['exposicao']
        # sheet_A[f'D{3+idx}'] = row['Nome Empresarial do Agente'] #"Mensagem qualquer"

    workbook.save(path_excel)

def preencher_portifolio(df_dados_portifolio:pd.DataFrame, tabela:str, path_excel:str, sigla_agente:str):
    workbook = openpyxl.load_workbook(path_excel)

    if sigla_agente in workbook:
        sheet_A = workbook[sigla_agente]
    else:
        sheet_base = workbook['SIGLA AGENTE A']
        sheet_A = workbook.copy_worksheet(sheet_base)
        sheet_A.title = sigla_agente
        if sigla_agente in PATRIMONIO_LIQUIDO_AJUSTADO:
            sheet_A['C1'] = PATRIMONIO_LIQUIDO_AJUSTADO[sigla_agente]

    mes_inicio = df_dados_portifolio.keys().min()
    # for idx, row in df_dados_portifolio.iterrows():
    for idx in INDEX_DECLARACAO_MAPPING:
        try:
            row = df_dados_portifolio.loc[idx]
        except:
            continue
        for i_mes in range(row.shape[0]):
            mes_ref = mes_inicio + relativedelta(months=i_mes)
            col = ORDEM_ALFABETO[2+i_mes]

            if tabela == 'fixo':
                linha = INDEX_DECLARACAO_MAPPING[idx]
            elif tabela == 'pld+':
                linha = INDEX_DECLARACAO_MAPPING[idx]+16

            if idx not in ['pm_compra','pm_venda']:

                num_horas_mes = calendar.monthrange(mes_ref.year, mes_ref.month)[1]*24
                sheet_A[f'{col}{linha}'] = row.loc[mes_ref]/num_horas_mes
            else:
                sheet_A[f'{col}{linha}'] = row.loc[mes_ref]

    workbook.save(path_excel)



def calcula_WXE_varejista(carteira_varejista,portifolio_operacao_fixo,portifolio_valorTotal_fixo,portifolio_precoMedio_fixo,meses):

    portifolio_operacao_fixo_sem_varejista = portifolio_operacao_fixo.copy()

    #varejista na operacao
    carteira_varejista_fixo = carteira_varejista.groupby(['Operação','mes_ref'])['Qtd vigente (MWh)'].sum().reset_index()
    carteira_varejista_fixo = pd.pivot_table(carteira_varejista_fixo, index='Operação', columns='mes_ref', values='Qtd vigente (MWh)')
    carteira_varejista_fixo = utils.formatar_dataframe(carteira_varejista_fixo, meses)

    if 'Venda' not in carteira_varejista_fixo.index:
        carteira_varejista_fixo.loc['Venda'] = carteira_varejista_fixo.loc['Compra']
    if 'Compra' not in carteira_varejista_fixo.index:
        carteira_varejista_fixo.loc['Compra'] = carteira_varejista_fixo.loc['Venda']

    portifolio_operacao_fixo += carteira_varejista_fixo.fillna(0)
    
    #varejista no preco medio
    filtro_compra_varejista = carteira_varejista['Operação'] == 'Compra'
    carteira_varejista.loc[filtro_compra_varejista,'quantidade_sinal'] = carteira_varejista.loc[filtro_compra_varejista, 'Qtd vigente (MWh)']

    filtro_venda_varejista = carteira_varejista['Operação'] == 'Venda'
    carteira_varejista.loc[filtro_venda_varejista,'quantidade_sinal'] = -1*carteira_varejista.loc[filtro_venda_varejista, 'Qtd vigente (MWh)']

    carteira_varejista['valor_operacao'] = carteira_varejista['quantidade_sinal']*carteira_varejista['Preço Vigente']

    varejista_valorTotal_fixo = carteira_varejista.groupby(['Operação','mes_ref'])['valor_operacao'].sum().reset_index()
    varejista_valorTotal_fixo = pd.pivot_table(varejista_valorTotal_fixo, index='Operação', columns='mes_ref', values='valor_operacao')

    if 'Venda' not in varejista_valorTotal_fixo.index:
        varejista_valorTotal_fixo.loc['Venda'] = 0
    if 'Compra' not in varejista_valorTotal_fixo.index:
        varejista_valorTotal_fixo.loc['Compra'] = 0

    portifolio_valorTotal_fixo += varejista_valorTotal_fixo

    # Mudança apenas no preco médio de venda
    portifolio_precoMedio_fixo.loc['Venda'] = portifolio_valorTotal_fixo.loc['Venda']/portifolio_operacao_fixo.loc['Venda']

    return portifolio_operacao_fixo , portifolio_precoMedio_fixo

def agrega_resultados_portifolio_pldPlus(portifolio_submercado_pldPlus,portifolio_classe_pldPlus,portifolio_operacao_pldPlus,portifolio_precoMedio_pldPlus,portifolio_net_pldPlus):
    portifolio_pldPlus = pd.DataFrame()
    portifolio_pldPlus = pd.concat([portifolio_pldPlus, portifolio_submercado_pldPlus])
    portifolio_pldPlus = pd.concat([portifolio_pldPlus, portifolio_classe_pldPlus])
    portifolio_pldPlus = pd.concat([portifolio_pldPlus, portifolio_operacao_pldPlus.loc[['Compra']]])
    portifolio_pldPlus = pd.concat([portifolio_pldPlus, portifolio_precoMedio_pldPlus.loc[['Compra']].rename(index={'Compra': 'pm_compra'})*-1])
    portifolio_pldPlus = pd.concat([portifolio_pldPlus, portifolio_operacao_pldPlus.loc[['Venda']]])
    portifolio_pldPlus = pd.concat([portifolio_pldPlus, portifolio_precoMedio_pldPlus.loc[['Venda']].rename(index={'Venda': 'pm_venda'})])
    portifolio_pldPlus = pd.concat([portifolio_pldPlus, portifolio_net_pldPlus])
    return portifolio_pldPlus

def agrega_resultados_portifolio_fixo(portifolio_submercado_fixo,portifolio_classe_fixo,portifolio_operacao_fixo,portifolio_precoMedio_fixo,portifolio_net_fixo):
    #Agregando os dados de preenchiento 
    portifolio_fixo = pd.DataFrame()
    portifolio_fixo = pd.concat([portifolio_fixo, portifolio_submercado_fixo])
    portifolio_fixo = pd.concat([portifolio_fixo, portifolio_classe_fixo])
    portifolio_fixo = pd.concat([portifolio_fixo, portifolio_operacao_fixo.loc[['Compra']]])
    portifolio_fixo = pd.concat([portifolio_fixo, portifolio_precoMedio_fixo.loc[['Compra']].rename(index={'Compra': 'pm_compra'})])
    portifolio_fixo = pd.concat([portifolio_fixo, portifolio_operacao_fixo.loc[['Venda']]])
    portifolio_fixo = pd.concat([portifolio_fixo, portifolio_precoMedio_fixo.loc[['Venda']].rename(index={'Venda': 'pm_venda'})*-1])
    portifolio_fixo = pd.concat([portifolio_fixo, portifolio_net_fixo])
    return portifolio_fixo

def preencher_portifolio_PLDPlus(sigla_agente:str,carteira_agente:pd.DataFrame,meses:list,path_excel:str):

    filtro_precoVariavel = carteira_agente['portifolio'] == 'preco_variavel'

    portifolio_submercado_pldPlus = carteira_agente[filtro_precoVariavel].groupby(['Submercado','mes_ref'])['quantidade_sinal'].sum().reset_index()
    portifolio_submercado_pldPlus = pd.pivot_table(portifolio_submercado_pldPlus, index='Submercado', columns='mes_ref', values='quantidade_sinal').fillna(0)

    if portifolio_submercado_pldPlus.shape[0] == 0:
        return 

    portifolio_classe_pldPlus = carteira_agente[filtro_precoVariavel].groupby(['Classe','mes_ref'])['quantidade_sinal'].sum().reset_index()
    portifolio_classe_pldPlus = pd.pivot_table(portifolio_classe_pldPlus, index='Classe', columns='mes_ref', values='quantidade_sinal').fillna(0)

    portifolio_classe_pldPlus.keys()
    portifolio_operacao_pldPlus = carteira_agente[filtro_precoVariavel].groupby(['Operação','mes_ref'])['Qtd vigente (MWh)'].sum().reset_index()
    portifolio_operacao_pldPlus = pd.pivot_table(portifolio_operacao_pldPlus, index='Operação', columns='mes_ref', values='Qtd vigente (MWh)').fillna(0)
    portifolio_classe_pldPlus = utils.formatar_dataframe(portifolio_classe_pldPlus, meses)

    if 'Venda' not in portifolio_operacao_pldPlus.index:
        portifolio_operacao_pldPlus.loc['Venda'] = 0
    if 'Compra' not in portifolio_operacao_pldPlus.index:
        portifolio_operacao_pldPlus.loc['Compra'] = 0

    portifolio_valorTotal_pldPlus = carteira_agente[filtro_precoVariavel].groupby(['Operação','mes_ref'])['exposicao'].sum().reset_index()
    portifolio_valorTotal_pldPlus = pd.pivot_table(portifolio_valorTotal_pldPlus, index='Operação', columns='mes_ref', values='exposicao')
    portifolio_precoMedio_pldPlus = (portifolio_valorTotal_pldPlus/portifolio_operacao_pldPlus).fillna(0)
    portifolio_precoMedio_pldPlus = utils.formatar_dataframe(portifolio_precoMedio_pldPlus, meses)

    if 'Venda' not in portifolio_precoMedio_pldPlus.index:
        portifolio_precoMedio_pldPlus.loc['Venda'] = 0
    if 'Compra' not in portifolio_precoMedio_pldPlus.index:
        portifolio_precoMedio_pldPlus.loc['Compra'] = 0


    portifolio_net_pldPlus = utils.calc_net(portifolio_operacao_pldPlus)

    portifolio_pldPlus = agrega_resultados_portifolio_pldPlus(
        portifolio_submercado_pldPlus,
        portifolio_classe_pldPlus,
        portifolio_operacao_pldPlus,
        portifolio_precoMedio_pldPlus,
        portifolio_net_pldPlus
    )

    preencher_portifolio(
        df_dados_portifolio= portifolio_pldPlus.fillna(0),
        tabela= 'pld+',
        path_excel= path_excel,
        sigla_agente= sigla_agente
        )
    
def preencher_portifolio_OperacaoFixo(carteira_varejista:pd.DataFrame, sigla_agente:str, carteira_agente:pd.DataFrame,meses:list,path_excel:str):

    filtro_precoVariavel = carteira_agente['portifolio'] == 'preco_variavel'

    portifolio_submercado_fixo = carteira_agente[~filtro_precoVariavel].groupby(['Submercado','mes_ref'])['quantidade_sinal'].sum().reset_index()
    portifolio_submercado_fixo = pd.pivot_table(portifolio_submercado_fixo, index='Submercado', columns='mes_ref', values='quantidade_sinal')
    portifolio_submercado_fixo = utils.formatar_dataframe(portifolio_submercado_fixo, meses)

    portifolio_classe_fixo = carteira_agente[~filtro_precoVariavel].groupby(['Classe','mes_ref'])['quantidade_sinal'].sum().reset_index()
    portifolio_classe_fixo = pd.pivot_table(portifolio_classe_fixo, index='Classe', columns='mes_ref', values='quantidade_sinal')
    portifolio_classe_fixo = utils.formatar_dataframe(portifolio_classe_fixo, meses)

    portifolio_operacao_fixo = carteira_agente[~filtro_precoVariavel].groupby(['Operação','mes_ref'])['Qtd vigente (MWh)'].sum().reset_index()
    portifolio_operacao_fixo = pd.pivot_table(portifolio_operacao_fixo, index='Operação', columns='mes_ref', values='Qtd vigente (MWh)')
    portifolio_operacao_fixo = utils.formatar_dataframe(portifolio_operacao_fixo, meses)

    if 'Venda' not in portifolio_operacao_fixo.index:
        portifolio_operacao_fixo.loc['Venda'] = 0
    if 'Compra' not in portifolio_operacao_fixo.index:
        portifolio_operacao_fixo.loc['Compra'] = 0

    portifolio_valorTotal_fixo = carteira_agente[~filtro_precoVariavel].groupby(['Operação','mes_ref'])['valor_operacao'].sum().reset_index()
    portifolio_valorTotal_fixo = pd.pivot_table(portifolio_valorTotal_fixo, index='Operação', columns='mes_ref', values='valor_operacao')

    portifolio_precoMedio_fixo = portifolio_valorTotal_fixo/portifolio_operacao_fixo
    portifolio_precoMedio_fixo = utils.formatar_dataframe(portifolio_precoMedio_fixo, meses)

    # Varejista inserido no agente WX
    if sigla_agente == 'WXE':
        portifolio_operacao_fixo, portifolio_precoMedio_fixo = calcula_WXE_varejista(
            carteira_varejista,
            portifolio_operacao_fixo,
            portifolio_valorTotal_fixo,
            portifolio_precoMedio_fixo,
            meses
        )

    if 'Venda' not in portifolio_precoMedio_fixo.index:
        portifolio_precoMedio_fixo.loc['Venda'] = 0
    if 'Compra' not in portifolio_precoMedio_fixo.index:
        portifolio_precoMedio_fixo.loc['Compra'] = 0

    portifolio_net_fixo = utils.calc_net(portifolio_operacao_fixo)

    portifolio_fixo = agrega_resultados_portifolio_fixo(
        portifolio_submercado_fixo,
        portifolio_classe_fixo,
        portifolio_operacao_fixo,
        portifolio_precoMedio_fixo,
        portifolio_net_fixo
        )

    preencher_portifolio(
        df_dados_portifolio= portifolio_fixo.fillna(0), 
        tabela='fixo', 
        path_excel= path_excel, 
        sigla_agente= sigla_agente
        )
