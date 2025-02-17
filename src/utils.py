def remover_ultimos_6_digitos(objeto):
    if isinstance(objeto, int):
        objeto = str(objeto)
    if isinstance(objeto, str):
        return objeto[:-6].zfill(8)
    else:
        return objeto

def formatar_dataframe(df, colunas):
    for col in colunas:
        if col not in df:
            df[col] = 0
    return df[colunas]

def calc_net(portifolio):
    #calcula o net
    portifolio_net_fixo = (portifolio.loc['Compra']-portifolio.loc['Venda'])
    portifolio_net_fixo.name = 'net'
    portifolio_net_fixo = portifolio_net_fixo.to_frame().T

    return portifolio_net_fixo

