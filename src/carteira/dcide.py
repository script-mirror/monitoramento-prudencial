import logging
import pandas as pd

logging.basicConfig(level=logging.INFO,
                    format='%(levelname)s:\t%(asctime)s\t %(name)s.py:%(lineno)d\t %(message)s',
                    datefmt='%Y-%m-%d %H:%M:%S',
                    handlers=[
                        logging.StreamHandler()
                    ])
logger = logging.getLogger(__name__)

def getCurvaDcide(pathCurvaDcide:str, evento:int) -> pd.DataFrame:
    logger.info('Carregando curva DCide...')

    curvaDecide = pd.read_excel(pathCurvaDcide, sheet_name='Divulgação', skiprows=7, usecols='O:S')
    curvaDecide['mes_ref'] = pd.to_datetime(curvaDecide['Evento.1'], format='%Y%m'+str(evento)[-3:])
    curvaDecide['mes_ref'] = curvaDecide.apply(lambda row: row['mes_ref'] + pd.DateOffset(months=int(row['Mês'][-1])), axis=1)
    curvaDecide = curvaDecide.rename(columns={'Referência.1':'Submercado', 'Fontes':'Classe_sem_CQ5', 'PLD (R$/MWh)':'curva_decid'})
    curvaDecide = curvaDecide[['mes_ref','Submercado','Classe_sem_CQ5','curva_decid']]
    return curvaDecide
