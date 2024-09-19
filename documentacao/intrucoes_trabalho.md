
  
  # Monitoramento prudencial  

## Descrição

O  **Monitoramento Prudencial**  é um importante mecanismo utilizado pela  **Câmara de Comercialização de Energia Elétrica (CCEE)**  para garantir a saúde financeira e a capacidade de pagamento dos agentes que atuam no mercado de comercialização de energia. Vamos entender os principais pontos desse processo:

1.  **Conceito e Base**: O Monitoramento Prudencial tem como base o cálculo e o acompanhamento do  **Fator de Alavancagem**  dos agentes. Esse fator é um índice comparativo entre a exposição ao risco e o patrimônio líquido ajustado da empresa. Em outras palavras, avalia a capacidade financeira de cada participante do setor elétrico.
    
2.  **Três Etapas**:
    
    -   **Passo A (Envio do Portfólio)**: Os associados à CCEE preenchem e enviam uma planilha contendo a quantificação do seu portfólio.
    -   **Passo B (Exposição Financeira)**: Os agentes informam os dados das cinco maiores contrapartes de contratos de energia.
    -   **Passo C (Fator de Alavancagem)**: Confirmação dos valores declarados e envio do fator calculado para a CCEE.

As informações mencionadas no passo A e B da estapa 2 são gerados de forma automatizadas pelo script **monitoramento_prudencial.py** que será explicado a seguir: 

## Uso

  

### Arquivos necessárias

- **Carteira atualizada**: Cópia da carteira atualizada no formato **CSV**, obtida através do sistema [Glorian](https://raizen-saas001.glorian.com.br/glorian/). Esta cópia deverá ser gerada utilizando o modelo "Portifólio (V2)", acrescido pela coluna contendo a informação "Descrição do contrato", a qual é utilizada para distinguir os contratos de varejistas.
- **Curva DCide**: Requer-se a disponibilização da informação atualizada da curva DCide, com os dados fornecidos pela [CCEE](https://www.ccee.org.br/).
- **InfoMercado**: Relatório mensal InfoMercado disponibilizado pela **CCEE** no [site](https://www.ccee.org.br/dados-e-analises/dados-mercado-mensal) 

### Estrutura das pastas
Estruturas das pastas 

```
monitoramento_prudencial/       # Diretório principal.
|- arquivos/                    # Pasta contendo os arquivos de entrada para rodar o script
	|- Carteiras/               # Cópias da carteira
	|- DCide/                   # Planilhas com as curvas DCide
	|- InfoMercado/             # Planilhas contendo os infomercados mensais
	|- modelos/                 # Planilhas modelos de planilhas das declarações
|- saida/                       # Arquivos de saída do script (Declarações preenchidas) 
|- monitoramento_prudencial.py  # Script principal
```
### Configuração
Partindo do pressuposto que o script esteja no diretório :

	`.\monitoramento_prudencial`

1. Abra o script **monitoramento_prudencial.py**, encontrado no diretório principal, e proceda à edição da variável *evento* com a data e o número do evento equivalente da semana desejada, seguindo o padrão AAAAMMEEE, onde AAAA representa o ano com 4 dígitos, MM o mês com 2 dígitos e EEE o evento com 3 dígitos. Por exemplo, 202402003 representa o terceiro evento de fevereiro de 2024.

2. Faça o download de uma cópia atualizada da carteira no [Glorian](https://raizen-saas001.glorian.com.br/glorian/), utilizando o modelo "Portifólio (V2)", adicionando a coluna "Descrição do contrato". Coloque o arquivo no seguinte diretório:

		`.\monitoramento_prudencial\arquivos\Carteiras\` 

Em seguida, atualize a variável *nome_carteira* do script com o nome da carteira baixada.

3. Baixe a última versão do "InfoMercado - Dados Individuais" do mês [Mercado Mensal - CCEE](https://www.ccee.org.br/dados-e-analises/dados-mercado-mensal) e coloque-o dentro do diretório:

		`.\monitoramento_prudencial\arquivos\InfoMercado\`

4. É necessário ter uma curva DCide atualizada para o evento atual.  Crie uma cópia da planilha *DCide YYYYMMEEEE.xlsx e atualize os valores com os dados fornecidos pela CCEE na página do "Monitoramento Prudencial". Os valores atualizados podem ser conferidos dentro do bloco "Portfólio", onde os dados da curva CONV são obtidos na aba "Vértice" e os demais tipos na aba "Spreads". Após a atualização das informações, insira a planilha atualizada no diretório:

		`.\wx_monitoramento_prudencial\arquivos\DCide\` 

### Rodar
Para rodar o script, é necessário ter instalado na máquina o python
1. Após atualizar todos os arquivos mencionados no passo de configuração, abra o CMD e rode o script:
```
# Vá até o aonde o script está localizado
$ cd .\monitoramento_prudencial\arquivos\InfoMercado\
# Executar o script
$ python .\monitoramento_prudencial.py
```
2. O script tentará estabelecer a conexão entre os CNPJs das contrapartes e os agentes através dos dados contidos na planilha do InfoMercado. Contudo, é importante observar que a referida planilha do InfoMercado possui um atraso de 2 meses, o que implica que algumas contrapartes podem ainda não terem realizado a migração. Caso essa situação ocorra, o sistema automatizado produzirá uma planilha e solicitará ao usuário que atualize a "Sigla do Agente" para todas as unidades que ainda não foram migradas.

	 `.\wx_monitoramento_prudencial\arquivos\InfoMercado\contrapartes_faltantes_yyyymm00x.xlsx`

Se não houver uma sigla atribuída às contrapartes, é necessário criar uma sigla única para cada uma delas. Alternativamente, é possível deixar o campo "Nome Empresarial do Agente" sem o CNPJ associado. Para isso, pode-se utilizar a seguinte fórmula:

`=SEERRO(EXT.TEXTO(B2; PROCURAR("-"; B2; PROCURAR("-"; B2) + 1) + 1; NÚM.CARACT(B2) - PROCURAR("-"; B2; PROCURAR("-"; B2) + 1)); "")`

3. Após atualizar a tabela, rode novamente o script e as saídas vão estar em

`.\wx_monitoramento_prudencial\saida\`

4. Copie os arquivos de entrada e saída para a pasta do [sharepoint](https://minhaticloud.sharepoint.com/sites/DBMPCCEE) possibilitando rodar novamente no futuro com os dados do passado

