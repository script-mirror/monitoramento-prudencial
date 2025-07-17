import os
import logging
import pandas as pd
import pdb
from src.constants import AGENTES_MAPPING

logging.basicConfig(level=logging.INFO,
                    format='%(levelname)s:\t%(asctime)s\t %(name)s.py:%(lineno)d\t %(message)s',
                    datefmt='%Y-%m-%d %H:%M:%S',
                    handlers=[
                        logging.StreamHandler()
                    ])
logger = logging.getLogger(__name__)

def carregarContratosCarteira(pathCarteira, mes_inicial, mes_final):

    logger.info('Carregando contratos da carteira...')
    carteira = {}

    df_carteira = pd.read_csv(pathCarteira, encoding='latin', sep=';', decimal=",", thousands='.',low_memory=False)
    df_carteira['Estabelecimento'] = df_carteira['Estabelecimento'].replace(AGENTES_MAPPING)
    df_carteira['mes_ref'] = pd.to_datetime(df_carteira['Ano'].astype(str) + '-' + df_carteira['Mês'].astype(str) +'-1')

    estabelecimentos = df_carteira['Estabelecimento'].unique()

    filtro1 = df_carteira['mes_ref'] >= mes_inicial 
    filtro2 = df_carteira['mes_ref'] < mes_final 
    filtro3 = ~df_carteira['Descrição do contrato'].str.contains('varejista', na=False, case=False)
    
    # Gabriel pediu pra retirar esse tipo de contratos
    tipos_desconsiderar = ['CCUST', 'CGF', 'CIREC', 'ENCCTA-C', 'ENCCTA-F', 'VACR', 'VCCEAR - Q', 'VCCEAR-D', 'VCER', 'VGR', 'CACR']
    filtro4 = ~df_carteira['Tipo'].isin(tipos_desconsiderar)

    for estabelecimento in estabelecimentos:
        filtro5 = df_carteira['Estabelecimento'] == estabelecimento
        carteira[estabelecimento] = df_carteira[filtro1 & filtro2 & filtro3 & filtro4 & filtro5]

        if estabelecimento == 'WXE':
            carteira['WXE VAREJISTA'] = df_carteira[filtro1 & filtro2 & ~filtro3 & filtro4 & filtro5]

    return carteira


def organizar_carteira(carteira_estabelecimento: pd.DataFrame, curvaDecide: pd.DataFrame) -> pd.DataFrame:

    filtro_compra = carteira_estabelecimento['Operação'] == 'Compra'
    carteira_estabelecimento.loc[filtro_compra,'quantidade_sinal'] = carteira_estabelecimento.loc[filtro_compra, 'Qtd vigente (MWh)']

    filtro_venda = carteira_estabelecimento['Operação'] == 'Venda'
    carteira_estabelecimento.loc[filtro_venda,'quantidade_sinal'] = -1*carteira_estabelecimento.loc[filtro_venda, 'Qtd vigente (MWh)']
    carteira_estabelecimento['Classe_sem_CQ5'] = carteira_estabelecimento['Classe'].replace({'CQ5':'I5'})

    carteira_estabelecimento['Preço Original'] = carteira_estabelecimento['Preço Original'].str.strip()
    filtro_precoVariavel = carteira_estabelecimento['Preço Original'].str.startswith(('PLD', 'pld'), na=False)

    carteira_preco_fixo = carteira_estabelecimento[~filtro_precoVariavel].copy()
    carteira_preco_fixo['portifolio'] = 'preco_fixo'
    carteira_preco_spread = carteira_estabelecimento[filtro_precoVariavel].copy()
    carteira_preco_spread['portifolio'] = 'preco_variavel'

    carteira_precoFixo = pd.merge(carteira_preco_fixo , curvaDecide, on=['mes_ref','Submercado','Classe_sem_CQ5'], how='left')
    
    carteira_precoFixo['Preço Original'] = carteira_precoFixo['Preço Original'].str.replace('.','').str.replace(',','.').astype(float)

    curvaDecide_somente_conv = curvaDecide[curvaDecide['Classe_sem_CQ5'] == 'CONV'].drop('Classe_sem_CQ5', axis=1)
    carteira_precoSpread = pd.merge(carteira_preco_spread , curvaDecide_somente_conv, on=['mes_ref','Submercado'], how='left')
    carteira_precoSpread['Preço Vigente'] = carteira_precoSpread['curva_decid'] + carteira_precoSpread['Preço Original'].str.replace(' ','', regex=False).str.replace('PLD','', regex=False).str.replace(',','.', regex=False).str.replace('+','', regex=False).astype(float)
    
    if carteira_precoFixo.shape[0]>0 and carteira_precoSpread.shape[0]>0:
        carteira_completa = pd.concat([carteira_precoFixo, carteira_precoSpread])
    elif carteira_precoFixo.shape[0]>0:
        carteira_completa = carteira_precoFixo
    elif carteira_precoSpread.shape[0]>0:
        carteira_completa = carteira_precoSpread

    carteira_completa['exposicao'] = carteira_completa['quantidade_sinal']*(carteira_completa['curva_decid']-carteira_completa['Preço Vigente'])
    carteira_completa['valor_operacao'] = carteira_completa['quantidade_sinal']*carteira_completa['Preço Vigente']

    return carteira_completa
