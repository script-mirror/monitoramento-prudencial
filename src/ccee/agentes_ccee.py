import os
import logging
import pandas as pd
from src.ccee import service as api_info_mercado_ccee
from src.constants import PATH_INFO_MERCADO
from src import utils

logging.basicConfig(level=logging.INFO,
                    format='%(levelname)s:\t%(asctime)s\t %(name)s.py:%(lineno)d\t %(message)s',
                    datefmt='%Y-%m-%d %H:%M:%S',
                    handlers=[
                        logging.StreamHandler()
                    ])
logger = logging.getLogger(__name__)

def get_info_unidades()->pd.DataFrame:

    info_carga = api_info_mercado_ccee.get_info_carga()

    info_carga = info_carga[['CNPJ_CARGA', 'COD_PERF_AGENTE']]
    info_carga.columns = ['CNPJ','cod']
    info_carga['cod'] = info_carga['cod'].astype(int)
    idx = info_carga['CNPJ'].drop_duplicates(keep='last').index
    info_carga = info_carga.loc[idx].copy()
    info_carga = info_carga.dropna()
    info_carga.reset_index(drop=True, inplace=True)

    info_perfis = api_info_mercado_ccee.get_info_perfil()

    info_perfis = info_perfis[['COD_PERF_AGENTE','CNPJ','NOME_EMPRESARIAL','COD_AGENTE','SIGLA_AGENTE']]
    info_perfis.columns = ['cod','CNPJ','Nome Empresarial do Agente','Cód. Agente','Sigla do Agente']
    info_perfis['cod'] = info_perfis['cod'].astype(int)
    info_perfis = info_perfis.drop_duplicates()

    informacao_completa = pd.merge(info_carga , info_perfis, on='cod', how='left', suffixes=('_carga', '_agente'))
    informacao_completa = informacao_completa.drop('cod', axis=1)

    info_perfis.rename(columns={'CNPJ':'CNPJ_agente'}, inplace=True)
    informacao_completa = pd.concat([informacao_completa, info_perfis.drop('cod', axis=1)])

    idx = informacao_completa['CNPJ_carga'].isna()
    informacao_completa.loc[idx, 'CNPJ_carga'] = informacao_completa.loc[idx,'CNPJ_agente']

    informacao_completa = informacao_completa.drop_duplicates()

    return informacao_completa

def check_agentes_desconhecidos(carteira: pd.DataFrame,info_unidades: pd.DataFrame,evento:int) -> pd.DataFrame:

    df_agentes_desconhecidos = pd.DataFrame()
    for estabelecimento in carteira:
        if estabelecimento == 'WXE VAREJISTA':
            continue

        carteira_estabelecimento = carteira[estabelecimento]
        
        if carteira_estabelecimento.shape[0] == 0:
            continue

        else:
            carteira_estabelecimento['CNPJ'] = carteira_estabelecimento['CNPJ'].str.replace('[./-]', '', regex=True)
            carteira_estabelecimento['CNPJ_raiz'] = carteira_estabelecimento['CNPJ'].apply(utils.remover_ultimos_6_digitos)
            carteira[estabelecimento] = pd.merge( carteira_estabelecimento, info_unidades, on='CNPJ_raiz', how='left')
            
            if carteira[estabelecimento]['Sigla do Agente'].isna().any():
                f_agentes_desconhecidos = carteira[estabelecimento]['Sigla do Agente'].isna()
                df_tmp = carteira[estabelecimento].loc[f_agentes_desconhecidos, ['CNPJ_x', 'Contraparte', 'mes_ref']].groupby(['CNPJ_x','Contraparte'])['mes_ref'].min()
                df_agentes_desconhecidos = pd.concat([df_agentes_desconhecidos, df_tmp.to_frame().reset_index()])

    if df_agentes_desconhecidos.shape[0]:
        df_agentes_desconhecidos['Sigla do Agente'] = None
        df_agentes_desconhecidos.rename(columns={'Contraparte':'Nome Empresarial do Agente','CNPJ_x':'CNPJ', 'mes_ref':'Primeiro mes'},inplace=True)
        path_saida = os.path.join(PATH_INFO_MERCADO, f'contrapartes_faltantes_{evento}.xlsx')
        df_agentes_desconhecidos['Sigla do Agente'] = df_agentes_desconhecidos['Nome Empresarial do Agente'].apply(lambda x: x.split('-')[-1] if '-' in x else '') 
        df_agentes_desconhecidos[['CNPJ', 'Nome Empresarial do Agente', 'Sigla do Agente', 'Primeiro mes']].to_excel(path_saida, index=False)

        logger.info(f'Um arquivo auxiliar para contrapartes faltantes foi criado.')
        logger.info('=' * 60)
        logger.info('\033[1;32mATENÇÃO: Execute o script novamente!\033[0m')
        logger.info('=' * 60)

        quit()
    
    return carteira

def carregarDadosContrapartes(path_infoContrapartesComplementar:str) -> pd.DataFrame:

    logger.info('Carregando informações de contrapartes...')


    info_unidades = get_info_unidades()
    info_unidades.drop_duplicates(inplace=True)
    info_unidades.rename(columns={'CNPJ_carga':'CNPJ'}, inplace=True)
    info_unidades['CNPJ_raiz'] = info_unidades['CNPJ'].apply(utils.remover_ultimos_6_digitos)
    info_unidades = info_unidades.drop_duplicates(subset='CNPJ_raiz', keep='first')
    
    # info_unidades = pd.read_csv(path_infoContrapartes,dtype={'CNPJ_raiz':'str'})
    info_unidades['CNPJ_raiz'] = info_unidades['CNPJ_raiz'].str.zfill(8)

    if os.path.exists(path_infoContrapartesComplementar):
        infoUnidadesComplementar = pd.read_excel(path_infoContrapartesComplementar,dtype={'CNPJ':'str'})
        infoUnidadesComplementar['CNPJ'] = infoUnidadesComplementar['CNPJ'].str.zfill(8)
        infoUnidadesComplementar = infoUnidadesComplementar.assign(CNPJ_agente=pd.Series([float('nan')] * len(infoUnidadesComplementar)))
        infoUnidadesComplementar = infoUnidadesComplementar.assign(cod_agente=pd.Series([float('nan')] * len(infoUnidadesComplementar)))
        infoUnidadesComplementar.drop('Primeiro mes',axis=1,inplace=True)
        infoUnidadesComplementar.rename(columns={'CNPJ_carga':'CNPJ', 'cod_agente':'Cód. Agente'}, inplace=True)
        infoUnidadesComplementar['CNPJ_raiz'] = infoUnidadesComplementar['CNPJ'].apply(utils.remover_ultimos_6_digitos)
        infoUnidadesComplementar.drop_duplicates(keep='first', subset='CNPJ_raiz', inplace=True)
        
        lista_cnpjraiz_complementar = infoUnidadesComplementar['CNPJ_raiz'].to_list()
        f1 = info_unidades['CNPJ_raiz'].isin(lista_cnpjraiz_complementar)
        info_unidades.drop(info_unidades[f1].index, inplace=True)

        info_unidades = pd.concat([info_unidades,infoUnidadesComplementar])

    info_unidades['CNPJ_raiz'] = info_unidades['CNPJ_raiz'].astype(str).str.zfill(8)

    #FACO ISSO PQ O CNPJ ESTA COMO O DA FILIAL DA ELETROBRAS e NAO a ELETROBRAS em si
    info_unidades['CNPJ'] = info_unidades['CNPJ'].replace(1180000207,1180000126)
    info_unidades['CNPJ_agente'] = info_unidades['CNPJ_agente'].replace(float('1180000207'),float(1180000126)) 

    return info_unidades
