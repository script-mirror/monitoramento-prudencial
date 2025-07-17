import os
import pdb
import locale
import shutil
import logging
import datetime
from dateutil.relativedelta import relativedelta

from src.ccee import agentes_ccee 
from src.carteira import carteira_glorian 
from src.carteira import dcide 
from src import declaracoes as planilha_declaracao
from monitoramento_prudencial import get_latest_carteira_file, get_latest_event

from src.constants import PATH_DCIDE, PATH_CARTEIRAS, REPOSITORIO_SHAREPOINT,PATH_INFO_MERCADO

locale.setlocale(locale.LC_TIME, 'pt_BR.utf8')
logging.basicConfig(level=logging.INFO,
                    format='%(levelname)s:\t%(asctime)s\t %(name)s.py:%(lineno)d\t %(message)s',
                    datefmt='%Y-%m-%d %H:%M:%S',
                    handlers=[
                        logging.StreamHandler()
                    ])
logger = logging.getLogger(__name__)

def copiar_para_sharepoint(evento:int, paths_declaracoes:list, paths_outros:list):

    # Copia dos arquivos para o sharepoint
    path_evento_sharepoint = os.path.join(REPOSITORIO_SHAREPOINT, str(evento))
    logger.info(path_evento_sharepoint)
    os.makedirs(path_evento_sharepoint, exist_ok=True)

    path_evento_outros_sharepoint =  os.path.join(path_evento_sharepoint, "dados", "outros")
    os.makedirs(path_evento_outros_sharepoint, exist_ok=True)

    for key in paths_declaracoes:
        src = paths_declaracoes[key]
        nome_arquivo = os.path.basename(src)
        
        dst = os.path.join(path_evento_sharepoint, nome_arquivo)
        flag_copiar = True
        if os.path.exists(dst):
            flag_copiar = int(input("O arquivo ja existe no sharepoint, deseja substituir: [1:sim, 0: Não]\n"))
        if flag_copiar:
            shutil.copyfile(src, dst)

    for src in paths_outros:
        nome_arquivo = os.path.basename(src)
        dst = os.path.join(path_evento_outros_sharepoint, nome_arquivo)
        flag_copiar = True
        if os.path.exists(dst):
            flag_copiar = int(input("O arquivo ja existe no sharepoint, deseja substituir: [1:sim, 0: Não]\n"))
        if flag_copiar:
            shutil.copyfile(src, dst)

def monitoramentoPrudencial(data_ref, evento, num_meses,info_unidades, carteira, curvaDecide):

    logger.info('Iniciando monitoramento prudencial...')

    path_planilhas = planilha_declaracao.criar_arquivos_base(evento)
    meses = [data_ref + relativedelta(months=x) for x in range(num_meses)]

    # Verifica se existem contrapartes desconhecidas, se tiver criar o arquivo auxiliar e encerra o script
    carteira = agentes_ccee.check_agentes_desconhecidos(
        carteira,
        info_unidades,
        evento
        )

    for estabelecimento in carteira:
        logger.info(estabelecimento)


        # Varejista será considerado dentro do estabelecimento da WXE(RAIZEN POWER)
        if estabelecimento == 'WXE VAREJISTA':
            continue
        
        carteira_varejista = None
        if estabelecimento == 'WXE':
            carteira_varejista = carteira['WXE VAREJISTA']
        

        carteira_estabelecimento = carteira[estabelecimento]
        
        if carteira_estabelecimento.shape[0] == 0:
            continue
        
        carteira_completa = carteira_glorian.organizar_carteira(
            carteira_estabelecimento,
            curvaDecide
            )

        planilha_declaracao.preencher_contrapartes(
            carteira_agente = carteira_completa,
            sigla_agente = estabelecimento,
            meses = meses,
            path_excel = path_planilhas['contrapartes']
            )
        
        planilha_declaracao.preencher_portifolio_OperacaoFixo(
            carteira_varejista = carteira_varejista,
            sigla_agente = estabelecimento,
            carteira_agente = carteira_completa,
            meses = meses,
            path_excel = path_planilhas['portfolio']
            )

        planilha_declaracao.preencher_portifolio_PLDPlus(
            sigla_agente = estabelecimento,
            carteira_agente = carteira_completa,
            meses = meses,
            path_excel = path_planilhas['portfolio']
            )
        
    for planilha in path_planilhas: logger.info(path_planilhas[planilha])

    logger.info("Finalizado!")

    return path_planilhas


if __name__ == '__main__':

    # Automatically find the latest file and event
    try:
        nome_carteira = get_latest_carteira_file()
        evento = get_latest_event()
        logger.info(f"Using latest portfolio file: {nome_carteira}")
        logger.info(f"Using event number: {evento}")
        
        # Uncomment to override automatic selection:
        # nome_carteira = r'Portifólio_(V2)_20250307095114179.csv'
        # evento = 202502003
    except Exception as e:
        logging.error(f"Error finding latest file or event: {e}")
        # Fallback to default values
        nome_carteira = r'Portifólio_(V2)_20250307095114179.csv'
        evento = 202502003
        logging.warning("Using default values instead")

    # Não editar a partir daqui
    ano_ref = int(str(evento)[:4])
    mes_ref = int(str(evento)[4:6])
    mes_inicial = datetime.datetime(ano_ref, mes_ref, 1)
    
    num_meses = 7
    mes_final = mes_inicial + relativedelta(months=num_meses)

    pathCarteira = os.path.join(PATH_CARTEIRAS, nome_carteira)
    pathCurvaDcide = os.path.join(PATH_DCIDE, f'DCide {evento}.xlsx')
    path_infoContrapartesComplementar = os.path.join(PATH_INFO_MERCADO, f'contrapartes_faltantes_{evento}.xlsx')

    info_unidades = agentes_ccee.carregarDadosContrapartes(
        path_infoContrapartesComplementar
        )

    curvaDecide = dcide.getCurvaDcide(
        pathCurvaDcide,
        evento
        )
    
    
    carteira = carteira_glorian.carregarContratosCarteira(
        pathCarteira,
        mes_inicial,
        mes_final
        )

    path_planilhas = monitoramentoPrudencial(
        mes_inicial,
        evento,
        num_meses,
        info_unidades,
        carteira,
        curvaDecide
        )

    copiar_para_sharepoint(
        evento = evento,
        paths_declaracoes = path_planilhas,
        paths_outros = [pathCarteira,pathCurvaDcide],
        )