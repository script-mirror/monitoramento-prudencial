import requests
import pandas as pd


BASE_URL = 'https://dadosabertos.ccee.org.br/api/3/action/datastore_search'


def get_data(resource_id, limit=32000, init_offset=0):

    all_records = []
    while True:
        # Montar a URL com offset
        url = f"{BASE_URL}?resource_id={resource_id}&limit={limit}&offset={init_offset}"
        
        response = requests.get(url)
        if response.status_code != 200:
            print(f"Erro ao buscar dados: {response.status_code}, {response.text}")
            break
        
        records = response.json().get('result', {}).get('records', [])

        if not records:
            break
        
        all_records.extend(records)
        
        init_offset += limit

    return all_records


#consumo: https://dadosabertos.ccee.org.br/dataset/parcela_carga_consumo/resource/b854f7bc-94a3-423a-96b7-2d4756ec77d1
def get_info_carga():

    resource_id = 'b854f7bc-94a3-423a-96b7-2d4756ec77d1'

    records = get_data(
        resource_id=resource_id,
    )
    info_carga = pd.DataFrame(records)
    return info_carga


# lista perfis: https://dadosabertos.ccee.org.br/dataset/lista_perfil/resource/97258b2b-0b96-4573-a7ed-893b6cfe0adb
def get_info_perfil():

    resource_id = '97258b2b-0b96-4573-a7ed-893b6cfe0adb'

    records = get_data(
        resource_id=resource_id,
    )
    info_perfil = pd.DataFrame(records)

    return info_perfil



