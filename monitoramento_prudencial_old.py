import os
import pdb
import shutil
import locale
import calendar
import datetime
import openpyxl
import shutil

import pandas as pd


from dateutil.relativedelta import relativedelta

locale.setlocale(locale.LC_TIME, 'pt_BR.utf8')

path_home =  os.path.expanduser('~')
path_modulo = os.path.dirname(__file__)
path_arquivos = os.path.join(path_modulo,'arquivos')
path_modelos = os.path.join(path_arquivos,'Modelos')
path_carteiras = os.path.join(path_arquivos,'Carteiras')
path_saida = os.path.join(path_modulo,'saida')


from src.ccee.service import get_info_carga, get_info_perfil


# C:\Users\cs341052\MinhaTI\Monitoramento Prudencial CCEE - Documentos\Repositório Declarações
REPOSITORIO_SHAREPOINT = os.path.join(path_home, "MinhaTI", "Monitoramento Prudencial CCEE - Documentos", "Repositório Declarações")

global pathCarteira
global pathCurvaDcide


patrimonio_liquido_ajustado = {}
# patrimonio_liquido_ajustado['WXE'] = 644191682
patrimonio_liquido_ajustado['WXE'] = 524191682 # atualizado tirando DUNAMIS

dict_agentes = {}
dict_agentes['2214-0234'] ='BIO BARRA'
dict_agentes['2214-0235'] ='BIO BARRA'
dict_agentes['2214-0236'] ='BIO BARRA'
dict_agentes['2213-0233'] ='BIO CAARAPO'
dict_agentes['2205-0225'] ='BIO COSTA PINTO'
dict_agentes['2210-0230'] ='BIO GASA'
dict_agentes['2204-0224'] ='BIO JATAI'
dict_agentes['2207-0227'] ='BIO MARACAI'
dict_agentes['2206-0226'] ='BIO MARACAI'
dict_agentes['2209-0229'] ='BIO MARACAI'
dict_agentes['2212-0232'] ='BIO MARACAI'
dict_agentes['2211-0231'] ='BIO RAFARD'
dict_agentes['2208-0228'] ='BIO UNIVALEM'
dict_agentes['2220-0250'] ='RAIZEN BIOGAS'
dict_agentes['BSV2-0052'] ='RAIZEN CSP VALE DO ROSARIO'
dict_agentes['BSV2-0050'] ='RAIZEN CSP VALE DO ROSARIO'
dict_agentes['BSV2-0051'] ='RAIZEN CSP VALE DO ROSARIO'
dict_agentes['BSV3-0055'] ='RAIZEN CS COM'
dict_agentes['BSV1-0048'] ='RAIZEN CS LEME'
dict_agentes['BSV2-0053'] ='RAIZEN CSP MB'
dict_agentes['BSV1-0049'] ='RAIZEN CS RIO BRILHANTE'
dict_agentes['BSV1-0047'] ='RAIZEN CS RIO BRILHANTE'
dict_agentes['BSV1-0046'] ='RAIZEN CS RIO BRILHANTE'
dict_agentes['BAR2-0027'] ='RAIZEN ENERGIA'
dict_agentes['CPO1-0058'] ='CAARAPO PR'
dict_agentes['2216-0245'] ='WXE'
dict_agentes['1600-0833'] ='COSAN BIOMASSA'


infoUnidades = None
carteira = {}
curvaDecide = None

for path in [path_arquivos, path_modelos, path_saida]:
    if not os.path.exists(path):
        os.makedirs(path)

def remover_ultimos_6_digitos(objeto):
    if isinstance(objeto, int):
        objeto = str(objeto)
    if isinstance(objeto, str):
        return objeto[:-6].zfill(8)
    else:
        return objeto



def getInfoUnidades():

    info_carga = get_info_carga()

    info_carga = info_carga[['CNPJ_CARGA', 'COD_PERF_AGENTE']]
    info_carga.columns = ['CNPJ','cod']
    info_carga['cod'] = info_carga['cod'].astype(int)
    idx = info_carga['CNPJ'].drop_duplicates(keep='last').index
    info_carga = info_carga.loc[idx].copy()
    info_carga = info_carga.dropna()
    info_carga.reset_index(drop=True, inplace=True)

    info_perfis = get_info_perfil()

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

def getCurvaDcide(pathCurvaDcide, evento):
    global curvaDecide
    curvaDecide = pd.read_excel(pathCurvaDcide, sheet_name='Divulgação', skiprows=7, usecols='O:S')
    curvaDecide['mes_ref'] = pd.to_datetime(curvaDecide['Evento.1'], format='%Y%m'+str(evento)[-3:])
    curvaDecide['mes_ref'] = curvaDecide.apply(lambda row: row['mes_ref'] + pd.DateOffset(months=int(row['Mês'][-1])), axis=1)
    curvaDecide = curvaDecide.rename(columns={'Referência.1':'Submercado', 'Fontes':'Classe_sem_CQ5', 'PLD (R$/MWh)':'curva_decid'})
    curvaDecide = curvaDecide[['mes_ref','Submercado','Classe_sem_CQ5','curva_decid']]
    return True

def atualizarDadosContrapartes(path_mapeamento_contrapartes):
    global infoUnidades


    infoUnidades = getInfoUnidades()
    infoUnidades.drop_duplicates(inplace=True)
    infoUnidades.rename(columns={'CNPJ_carga':'CNPJ'}, inplace=True)
    infoUnidades['CNPJ_raiz'] = infoUnidades['CNPJ'].apply(remover_ultimos_6_digitos)
    infoUnidades_uniques = infoUnidades.drop_duplicates(subset='CNPJ_raiz', keep='first')

    path_saida = os.path.join(path_mapeamento_contrapartes)
    infoUnidades_uniques.to_csv(path_saida, index=False)
    infoUnidades = infoUnidades_uniques

    print(path_saida)

    return True


def carregarDadosContrapartes(path_infoContrapartes,path_infoContrapartesComplementar=None):
    global infoUnidades
    infoUnidades = pd.read_csv(path_infoContrapartes,dtype={'CNPJ_raiz':'str'})
    infoUnidades['CNPJ_raiz'] = infoUnidades['CNPJ_raiz'].str.zfill(8)

    if os.path.exists(path_infoContrapartesComplementar):
        infoUnidadesComplementar = pd.read_excel(path_infoContrapartesComplementar,dtype={'CNPJ':'str'})
        infoUnidadesComplementar['CNPJ'] = infoUnidadesComplementar['CNPJ'].str.zfill(8)
        infoUnidadesComplementar = infoUnidadesComplementar.assign(CNPJ_agente=pd.Series([float('nan')] * len(infoUnidadesComplementar)))
        infoUnidadesComplementar = infoUnidadesComplementar.assign(cod_agente=pd.Series([float('nan')] * len(infoUnidadesComplementar)))
        infoUnidadesComplementar.drop('Primeiro mes',axis=1,inplace=True)
        infoUnidadesComplementar.rename(columns={'CNPJ_carga':'CNPJ', 'cod_agente':'Cód. Agente'}, inplace=True)
        infoUnidadesComplementar['CNPJ_raiz'] = infoUnidadesComplementar['CNPJ'].apply(remover_ultimos_6_digitos)
        infoUnidadesComplementar.drop_duplicates(keep='first', subset='CNPJ_raiz', inplace=True)
        
        lista_cnpjraiz_complementar = infoUnidadesComplementar['CNPJ_raiz'].to_list()
        f1 = infoUnidades['CNPJ_raiz'].isin(lista_cnpjraiz_complementar)
        infoUnidades.drop(infoUnidades[f1].index, inplace=True)

        infoUnidades = pd.concat([infoUnidades,infoUnidadesComplementar])
    return True

def carregarContratosCarteira(pathCarteira, mes_inicial, mes_final):
    global carteira

    df_carteira = pd.read_csv(pathCarteira, encoding='latin', sep=';', decimal=",", thousands='.')
    df_carteira['Estabelecimento'] = df_carteira['Estabelecimento'].replace(dict_agentes)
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

    return True

def criar_arquivos_base(evento):
    path_saida = os.path.join(path_modulo,'saida', str(evento))

    if os.path.exists(path_saida):
        # excluir = input('A pasta ja existe, deseja excluí-la? [1-Sim, 2-Não]')

        excluir = '1'
        if excluir.strip() == '1':
            shutil.rmtree(path_saida)

    os.makedirs(path_saida)

    path_planilhas = {}
    for file in ['declaracao-contrapartes-base.xlsx','declaracao-portfolio-base.xlsx']:
        pathSrc = os.path.join(path_modelos,file)
        pathDest = os.path.join(path_saida,file.replace('-base',''))

        path_planilhas[file.split('-')[1]] = pathDest

        shutil.copyfile(pathSrc, pathDest)

        workbook = openpyxl.load_workbook(pathDest)

        for sigla_agente in set(dict_agentes.values()):
            sheet_base = workbook['SIGLA AGENTE A']
            sheet_A = workbook.copy_worksheet(sheet_base)
            sheet_A.title = sigla_agente

            if sigla_agente in patrimonio_liquido_ajustado:
                sheet_A['C1'] = patrimonio_liquido_ajustado[sigla_agente]

        workbook.remove(sheet_base)
        workbook.save(pathDest)

    return path_planilhas

def preencher_declaracao_contrapartes(df_dados_contrapartes, path_excel, sigla_agente):

    workbook = openpyxl.load_workbook(path_excel)

    if sigla_agente in workbook:
        sheet_A = workbook[sigla_agente]
    else:
        sheet_base = workbook['SIGLA AGENTE A']
        sheet_A = workbook.copy_worksheet(sheet_base)
        sheet_A.title = sigla_agente

    df_dados_contrapartes = df_dados_contrapartes.reset_index()
    for idx, row in df_dados_contrapartes.iterrows():
        cnpj = str(int(row['CNPJ_agente'])).zfill(14)
        sheet_A[f'B{3+idx}'] = '{}.{}.{}/{}-{}'.format(cnpj[:2], cnpj[2:5], cnpj[5:8], cnpj[8:12], cnpj[12:14])
        # sheet_A[f'B{3+idx}'] = row['Sigla do Agente']
        sheet_A[f'C{3+idx}'] = row['exposicao']
        # sheet_A[f'D{3+idx}'] = row['Nome Empresarial do Agente'] #"Mensagem qualquer"

    workbook.save(path_excel)



alfabeto = 'ABCDEFGHIJKLMNOPQRSTUVWXYZ'
index = {}
index['SE/CO'] = 4
index['S'] = 5
index['NE'] = 6
index['N'] = 7
index['CONV'] = 8
index['I0'] = 9
index['I5'] = 10
index['CQ5'] = 11
index['I8'] = 12
index['I1'] = 13
index['Compra'] = 14
index['pm_compra'] = 15
index['Venda'] = 16
index['pm_venda'] = 17
index['net'] = 18


def preencher_declaracao_portifolio(df_dados_portifolio, tabela, path_excel, sigla_agente):
    global patrimonio_liquido_ajustado
    workbook = openpyxl.load_workbook(path_excel)

    if sigla_agente in workbook:
        sheet_A = workbook[sigla_agente]
    else:
        sheet_base = workbook['SIGLA AGENTE A']
        sheet_A = workbook.copy_worksheet(sheet_base)
        sheet_A.title = sigla_agente
        if sigla_agente in patrimonio_liquido_ajustado:
            sheet_A['C1'] = patrimonio_liquido_ajustado[sigla_agente]

    mes_inicio = df_dados_portifolio.keys().min()
    # for idx, row in df_dados_portifolio.iterrows():
    for idx in index:
        try:
            row = df_dados_portifolio.loc[idx]
        except:
            continue
        for i_mes in range(row.shape[0]):
            mes_ref = mes_inicio + relativedelta(months=i_mes)
            col = alfabeto[2+i_mes]

            if tabela == 'fixo':
                linha = index[idx]
            elif tabela == 'pld+':
                linha = index[idx]+16

            if idx not in ['pm_compra','pm_venda']:
                num_horas_mes = calendar.monthrange(mes_ref.year, mes_ref.month)[1]*24
                sheet_A[f'{col}{linha}'] = row.loc[mes_ref]/num_horas_mes
            else:
                sheet_A[f'{col}{linha}'] = row.loc[mes_ref]

    workbook.save(path_excel)


def finalizar_declaracoes(path_excels):

    for planilha in path_excels:
        workbook = openpyxl.load_workbook(path_excels[planilha])
        sheet_base = workbook['SIGLA AGENTE A']
        workbook.remove(sheet_base)
        workbook.save(path_excels[planilha])
        print(path_excels[planilha])




def formatar_dataframe(df, colunas):
    for col in colunas:
        if col not in df:
            df[col] = 0
    return df[colunas]


def monitoramentoPrudencial(data_ref, evento, num_meses):
    """
    The `monitoramentoPrudencial` function performs data processing and analysis
    on a given portfolio over a specified number of months, identifying unknown
    counterparties and generating output files for further review.
    
    :param data_ref: `data_ref` is the reference date for the monitoring process.
    It is a date in the format of YYYY-MM-DD from which the monitoring will start
    :param evento: The `evento` parameter in the `monitoramentoPrudencial`
    function is used to specify the type of event or operation being monitored. It
    could be a financial transaction, market activity, or any other relevant event
    that needs to be tracked and analyzed for prudential purposes. This parameter
    helps in
    :param num_meses: The `num_meses` parameter in the `monitoramentoPrudencial`
    function represents the number of months to consider for monitoring. This
    parameter determines the time frame for which the monitoring and analysis will
    be conducted. It specifies how many months of data should be included in the
    analysis starting from the `
    """
 
    global pathCarteira
    global pathCurvaDcide

    global infoUnidades
    global carteira
    global curvaDecide

    path_planilhas = criar_arquivos_base(evento)

    meses = [data_ref + relativedelta(months=x) for x in range(num_meses)]

    infoUnidades['CNPJ_raiz'] = infoUnidades['CNPJ_raiz'].astype(str).str.zfill(8)

    #FACO ISSO PQ O CNPJ ESTA COMO O DA FILIAL DA ELETROBRAS e NAO a ELETROBRAS em si
    infoUnidades['CNPJ'] = infoUnidades['CNPJ'].replace(1180000207,1180000126)
    infoUnidades['CNPJ_agente'] = infoUnidades['CNPJ_agente'].replace(float('1180000207'),float(1180000126)) 


    df_agentes_desconhecidos = pd.DataFrame()
    for estabelecimento in carteira:
        if estabelecimento == 'WXE VAREJISTA':
            continue
        carteira_estabelecimento = carteira[estabelecimento]
        if carteira_estabelecimento.shape[0] == 0:
            continue
        else:
            carteira_estabelecimento['CNPJ'] = carteira_estabelecimento['CNPJ'].str.replace('[./-]', '', regex=True)
            carteira_estabelecimento['CNPJ_raiz'] = carteira_estabelecimento['CNPJ'].apply(remover_ultimos_6_digitos)
            carteira[estabelecimento] = pd.merge( carteira_estabelecimento, infoUnidades, on='CNPJ_raiz', how='left')
            if carteira[estabelecimento]['Sigla do Agente'].isna().any():
                f_agentes_desconhecidos = carteira[estabelecimento]['Sigla do Agente'].isna()
                df_tmp = carteira[estabelecimento].loc[f_agentes_desconhecidos, ['CNPJ_x', 'Contraparte', 'mes_ref']].groupby(['CNPJ_x','Contraparte'])['mes_ref'].min()
                df_agentes_desconhecidos = pd.concat([df_agentes_desconhecidos, df_tmp.to_frame().reset_index()])

    if df_agentes_desconhecidos.shape[0]:
        df_agentes_desconhecidos['Sigla do Agente'] = None
        df_agentes_desconhecidos.rename(columns={'Contraparte':'Nome Empresarial do Agente','CNPJ_x':'CNPJ', 'mes_ref':'Primeiro mes'},inplace=True)
        path_saida = os.path.join(path_arquivos, 'InfoMercado', f'contrapartes_faltantes_{evento}.xlsx')
        df_agentes_desconhecidos['Sigla do Agente'] = df_agentes_desconhecidos['CNPJ'].apply(lambda x: x.split('-')[-1] if '-' in x else '')
        df_agentes_desconhecidos[['CNPJ', 'Nome Empresarial do Agente', 'Sigla do Agente', 'Primeiro mes']].to_excel(path_saida, index=False)
        print(f'execute novamente!')
        ### print('=SEERRO(EXT.TEXTO(B2; PROCURAR("-"; B2; PROCURAR("-"; B2) + 1) + 1; NÚM.CARACT(B2) - PROCURAR("-"; B2; PROCURAR("-"; B2) + 1)); "")')
        quit()


    for estabelecimento in carteira:
        print(estabelecimento)

        # Varejista será considerado dentro do perfil da WXE
        if estabelecimento == 'WXE VAREJISTA':
            continue

        carteira_estabelecimento = carteira[estabelecimento]
        
        if carteira_estabelecimento.shape[0] == 0:
            continue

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
        carteira_m_plus_3 = carteira_completa[carteira_completa['mes_ref'].isin(meses[:3])]
        carteira_soma_m_plus_3 = carteira_m_plus_3.groupby(['CNPJ_agente','Nome Empresarial do Agente'])['exposicao'].sum().reset_index()
        maiores_exposicoes = carteira_soma_m_plus_3.nlargest(5, 'exposicao')
        
        preencher_declaracao_contrapartes(maiores_exposicoes[maiores_exposicoes['exposicao'] > 0], path_planilhas['contrapartes'], estabelecimento)
        
        filtro_precoVariavel = carteira_completa['portifolio'] == 'preco_variavel'

        portifolio_submercado_fixo = carteira_completa[~filtro_precoVariavel].groupby(['Submercado','mes_ref'])['quantidade_sinal'].sum().reset_index()
        portifolio_submercado_fixo = pd.pivot_table(portifolio_submercado_fixo, index='Submercado', columns='mes_ref', values='quantidade_sinal')
        portifolio_submercado_fixo = formatar_dataframe(portifolio_submercado_fixo, meses)

        portifolio_classe_fixo = carteira_completa[~filtro_precoVariavel].groupby(['Classe','mes_ref'])['quantidade_sinal'].sum().reset_index()
        portifolio_classe_fixo = pd.pivot_table(portifolio_classe_fixo, index='Classe', columns='mes_ref', values='quantidade_sinal')
        portifolio_classe_fixo = formatar_dataframe(portifolio_classe_fixo, meses)

        portifolio_operacao_fixo = carteira_completa[~filtro_precoVariavel].groupby(['Operação','mes_ref'])['Qtd vigente (MWh)'].sum().reset_index()
        portifolio_operacao_fixo = pd.pivot_table(portifolio_operacao_fixo, index='Operação', columns='mes_ref', values='Qtd vigente (MWh)')
        portifolio_operacao_fixo = formatar_dataframe(portifolio_operacao_fixo, meses)

        if 'Venda' not in portifolio_operacao_fixo.index:
            portifolio_operacao_fixo.loc['Venda'] = 0
        if 'Compra' not in portifolio_operacao_fixo.index:
            portifolio_operacao_fixo.loc['Compra'] = 0

        portifolio_valorTotal_fixo = carteira_completa[~filtro_precoVariavel].groupby(['Operação','mes_ref'])['valor_operacao'].sum().reset_index()
        portifolio_valorTotal_fixo = pd.pivot_table(portifolio_valorTotal_fixo, index='Operação', columns='mes_ref', values='valor_operacao')

        portifolio_precoMedio_fixo = portifolio_valorTotal_fixo/portifolio_operacao_fixo
        portifolio_precoMedio_fixo = formatar_dataframe(portifolio_precoMedio_fixo, meses)

        # Varejista inserido no agente WX
        if estabelecimento == 'WXE':

            carteira_varejista = carteira['WXE VAREJISTA']
            carteira_varejista_fixo = carteira_varejista.groupby(['Operação','mes_ref'])['Qtd vigente (MWh)'].sum().reset_index()
            carteira_varejista_fixo = pd.pivot_table(carteira_varejista_fixo, index='Operação', columns='mes_ref', values='Qtd vigente (MWh)')
            carteira_varejista_fixo = formatar_dataframe(carteira_varejista_fixo, meses)

            if 'Venda' not in carteira_varejista_fixo.index:
                carteira_varejista_fixo.loc['Venda'] = carteira_varejista_fixo.loc['Compra']
            if 'Compra' not in carteira_varejista_fixo.index:
                carteira_varejista_fixo.loc['Compra'] = carteira_varejista_fixo.loc['Venda']
            
            portifolio_operacao_fixo += carteira_varejista_fixo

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

        if 'Venda' not in portifolio_precoMedio_fixo.index:
            portifolio_precoMedio_fixo.loc['Venda'] = 0
        if 'Compra' not in portifolio_precoMedio_fixo.index:
            portifolio_precoMedio_fixo.loc['Compra'] = 0


        portifolio_net_fixo = (portifolio_operacao_fixo.loc['Compra']-portifolio_operacao_fixo.loc['Venda'])
        portifolio_net_fixo.name = 'net'
        portifolio_net_fixo = portifolio_net_fixo.to_frame().T

        portifolio_fixo = pd.DataFrame()
        portifolio_fixo = pd.concat([portifolio_fixo, portifolio_submercado_fixo])
        portifolio_fixo = pd.concat([portifolio_fixo, portifolio_classe_fixo])
        portifolio_fixo = pd.concat([portifolio_fixo, portifolio_operacao_fixo.loc[['Compra']]])
        portifolio_fixo = pd.concat([portifolio_fixo, portifolio_precoMedio_fixo.loc[['Compra']].rename(index={'Compra': 'pm_compra'})])
        portifolio_fixo = pd.concat([portifolio_fixo, portifolio_operacao_fixo.loc[['Venda']]])
        portifolio_fixo = pd.concat([portifolio_fixo, portifolio_precoMedio_fixo.loc[['Venda']].rename(index={'Venda': 'pm_venda'})*-1])
        portifolio_fixo = pd.concat([portifolio_fixo, portifolio_net_fixo])
        preencher_declaracao_portifolio(portifolio_fixo.fillna(0), 'fixo', path_planilhas['portfolio'], estabelecimento)

        portifolio_submercado_pldPlus = carteira_completa[filtro_precoVariavel].groupby(['Submercado','mes_ref'])['quantidade_sinal'].sum().reset_index()
        portifolio_submercado_pldPlus = pd.pivot_table(portifolio_submercado_pldPlus, index='Submercado', columns='mes_ref', values='quantidade_sinal').fillna(0)

        if portifolio_submercado_pldPlus.shape[0] == 0:
            continue

        portifolio_classe_pldPlus = carteira_completa[filtro_precoVariavel].groupby(['Classe','mes_ref'])['quantidade_sinal'].sum().reset_index()
        portifolio_classe_pldPlus = pd.pivot_table(portifolio_classe_pldPlus, index='Classe', columns='mes_ref', values='quantidade_sinal').fillna(0)

        portifolio_classe_pldPlus.keys()
        portifolio_operacao_pldPlus = carteira_completa[filtro_precoVariavel].groupby(['Operação','mes_ref'])['Qtd vigente (MWh)'].sum().reset_index()
        portifolio_operacao_pldPlus = pd.pivot_table(portifolio_operacao_pldPlus, index='Operação', columns='mes_ref', values='Qtd vigente (MWh)').fillna(0)
        portifolio_classe_pldPlus = formatar_dataframe(portifolio_classe_pldPlus, meses)

        if 'Venda' not in portifolio_operacao_pldPlus.index:
            portifolio_operacao_pldPlus.loc['Venda'] = 0
        if 'Compra' not in portifolio_operacao_pldPlus.index:
            portifolio_operacao_pldPlus.loc['Compra'] = 0

        portifolio_valorTotal_pldPlus = carteira_completa[filtro_precoVariavel].groupby(['Operação','mes_ref'])['exposicao'].sum().reset_index()
        portifolio_valorTotal_pldPlus = pd.pivot_table(portifolio_valorTotal_pldPlus, index='Operação', columns='mes_ref', values='exposicao')
        portifolio_precoMedio_pldPlus = (portifolio_valorTotal_pldPlus/portifolio_operacao_pldPlus).fillna(0)
        portifolio_precoMedio_pldPlus = formatar_dataframe(portifolio_precoMedio_pldPlus, meses)

        if 'Venda' not in portifolio_precoMedio_pldPlus.index:
            portifolio_precoMedio_pldPlus.loc['Venda'] = 0
        if 'Compra' not in portifolio_precoMedio_pldPlus.index:
            portifolio_precoMedio_pldPlus.loc['Compra'] = 0

        
        portifolio_net_pldPlus = (portifolio_operacao_pldPlus.loc['Compra']-portifolio_operacao_pldPlus.loc['Venda'])
        
        portifolio_net_pldPlus.name = 'net'
        portifolio_net_pldPlus = portifolio_net_pldPlus.to_frame().T

        portifolio_pldPlus = pd.DataFrame()
        portifolio_pldPlus = pd.concat([portifolio_pldPlus, portifolio_submercado_pldPlus])
        portifolio_pldPlus = pd.concat([portifolio_pldPlus, portifolio_classe_pldPlus])
        portifolio_pldPlus = pd.concat([portifolio_pldPlus, portifolio_operacao_pldPlus.loc[['Compra']]])
        portifolio_pldPlus = pd.concat([portifolio_pldPlus, portifolio_precoMedio_pldPlus.loc[['Compra']].rename(index={'Compra': 'pm_compra'})*-1])
        portifolio_pldPlus = pd.concat([portifolio_pldPlus, portifolio_operacao_pldPlus.loc[['Venda']]])
        portifolio_pldPlus = pd.concat([portifolio_pldPlus, portifolio_precoMedio_pldPlus.loc[['Venda']].rename(index={'Venda': 'pm_venda'})])
        portifolio_pldPlus = pd.concat([portifolio_pldPlus, portifolio_net_pldPlus])

        preencher_declaracao_portifolio(portifolio_pldPlus.fillna(0), 'pld+', path_planilhas['portfolio'], estabelecimento)

    for planilha in path_planilhas:
        print(path_planilhas[planilha])

    print("Finalizado!")

 
    # Copia dos arquivos para o sharepoint
    # path_evento_sharepoint = os.path.join(REPOSITORIO_SHAREPOINT, str(evento))
    # print(path_evento_sharepoint)
    # if not os.path.exists(path_evento_sharepoint):
    # 	os.makedirs(path_evento_sharepoint)

    # path_evento_outros_sharepoint =  os.path.join(path_evento_sharepoint, "dados", "outros")
    # if not os.path.exists(path_evento_outros_sharepoint):
    # 	os.makedirs(path_evento_outros_sharepoint)

    # for key in path_planilhas:
    # 	src = path_planilhas[key]
    # 	nome_arquivo = os.path.basename(src)
    # 	dst = os.path.join(path_evento_sharepoint, nome_arquivo)
    # 	flag_copiar = True
    # 	if os.path.exists(dst):
    # 		flag_copiar = int(input("O arquivo ja existe no sharepoint, deseja substituir: [1:sim, 0: Não]\n"))
    # 	if flag_copiar:
    # 		shutil.copyfile(src, dst)

    # for src in [pathCarteira, pathCurvaDcide]:
    # 	nome_arquivo = os.path.basename(src)
    # 	dst = os.path.join(path_evento_outros_sharepoint, nome_arquivo)
    # 	flag_copiar = True
    # 	if os.path.exists(dst):
    # 		flag_copiar = int(input("O arquivo ja existe no sharepoint, deseja substituir: [1:sim, 0: Não]\n"))
    # 	if flag_copiar:
    # 		shutil.copyfile(src, dst)



if __name__ == '__main__':

    # Editar esses parametros
    nome_carteira = r'Portifólio_(V2)_20250220104546244.csv'
    evento = 202502001
    # Não editar a partir daqui

    ano_ref = int(str(evento)[:4])
    mes_ref = int(str(evento)[4:6])
    mes_inicial = datetime.datetime(ano_ref, mes_ref, 1)
    
    num_meses = 7
    mes_final = mes_inicial + relativedelta(months=num_meses)

    # Informercado sempre 2 meses atrás
    data_ultimo_informercado = mes_inicial - relativedelta(months=6)

    pathCarteira = os.path.join(path_carteiras, nome_carteira)
    path_mapeamentoContrapartes = os.path.join(path_arquivos, 'InfoMercado', f'mapeamento_contrapartes_infomercado_{data_ultimo_informercado.strftime("%b%Y")}.csv')
    path_infoContrapartesFaltantes = os.path.join(path_arquivos, 'InfoMercado', f'contrapartes_faltantes_{evento}.xlsx')
    pathCurvaDcide = os.path.join(path_arquivos, 'DCide', f'DCide {evento}.xlsx')
  

    if not os.path.exists(path_mapeamentoContrapartes):
        atualizarDadosContrapartes(path_mapeamentoContrapartes)

    getCurvaDcide(pathCurvaDcide, evento)

    carregarDadosContrapartes(path_mapeamentoContrapartes, path_infoContrapartesFaltantes)

    carregarContratosCarteira(pathCarteira, mes_inicial, mes_final)
    monitoramentoPrudencial(mes_inicial, evento, num_meses)