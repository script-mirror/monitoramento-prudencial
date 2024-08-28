
  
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

  

### Informações necessárias

- **Carteira atualizada**: Uma cópia da carteira atualizada no formato **CSV** baixada do [Glorian](https://raizen-saas001.glorian.com.br/glorian/). Essa cópia deverá ser gerada utilizando o template “Portifólio (V2)” acrescida pela coluna com a informação “Descrição do contrato”, na qual é utilizada para separar os contratos de varejistas.
- **Curva DCide**: Informação da curva DCide atualizado com os dados disponibilizados pela [CCEE](https://www.ccee.org.br/). 
- **InfoMercado**: Ultimo InfoMercado mensal disponibilizado pela **CCEE** no [site](https://www.ccee.org.br/dados-e-analises/dados-mercado-mensal) 

### Estrutura das pastas
Estruturas das pastas 

```
monitoramento_prudencial/ 		# Diretório principal.
|- arquivos/ 					# Pasta contendo os arquivos de entrada para rodar o script
	|- Carteiras/				# Cópias da carteira
	|- DCide/					# Planilhas com as curvas DCide
	|- InfoMercado/				# Planilhas contendo os infomercados mensais
	|- modelos/					# Planilhas modelos de planilhas das declarações
|- saida/						# Arquivos de saída do script (Declarações preenchidas) 
|- monitoramento_prudencial.py	# Script principal
```
### Configuração
Partindo do pressuposto que o script esteja no diretório :

`.\monitoramento_prudencial`

1. Abrir o script **monitoramento_prudencial.py**, localizado no diretório principal,  e editar a variável *evento* com a data e o o número do evento equivalente da semana desejada, seguindo o padrão AAAAMMEEE, onde AAAA seria o ano com 4 dígitos, MM o mês com 2 dígitos e EEE o evento com 3 dígitos. Por exemplo 202402003 representa o terceiro evento de fevereiro de 2024.

2. Baixar uma cópia atualizada da carteira no [glorian](https://raizen-saas001.glorian.com.br/glorian/) utilizando o template "Portifólio (V2)" adicionando a coluna "Descrição do contrato". Colocar o arquivo no seguinte diretório:

		`.\monitoramento_prudencial\arquivos\Carteiras\` 

e em seguida atualizar a variável *nome_carteira* do script com o nome da carteira baixada.

3. Baixar a ultima versão do "InfoMercado - Dados Individuais" do mês [Mercado Mensal - CCEE](https://www.ccee.org.br/dados-e-analises/dados-mercado-mensal) e colocar dentro do diretório:

		`.\monitoramento_prudencial\arquivos\InfoMercado\`

4. É necessário ter uma curva DCide atualizada para o evento atual. Criar uma uma cópia da planilha *DCide YYYYMMEEEE.xlsx* e atualizar os valores com os valores disponibilizados pela CCEE na página do "Monitoramento Prudencial". Os valores atualizados podem ser conferidos dentro do bloco "Portfólio", onde os dados da curva CONV são obtidos na aba "Vértice" e os outros tipos na aba "Spreads". Com as informações atualizadas e colocar a planilha atualida no diretório :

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
2. O script irá tentar conectar os CNPJs das ontrapartes com os agentes através dos dados presentes na planilha do InfoMercado. Porém a planilha do InfoMercado tem um atraso de 2 meses, e algumas contrapartes podem não terem migrado ainda. Caso ocorra, a automação irá gerar uma planilha e solicitar ao usuário para atuliazar a "Sigla do Agente" para todas as unidades faltantes. 

	 `.\wx_monitoramento_prudencial\arquivos\InfoMercado\contrapartes_faltantes_yyyymm00x.xlsx`

Caso não exista uma sigla ainda para as contrapartes, crie uma sigla unica para cada uma ou pode simplesmente deixar o nome do "Nome Empresarial do Agente" sem o CNPJ, para isso, você pode utilizar a formula:

`=SEERRO(EXT.TEXTO(B2; PROCURAR("-"; B2; PROCURAR("-"; B2) + 1) + 1; NÚM.CARACT(B2) - PROCURAR("-"; B2; PROCURAR("-"; B2) + 1)); "")`

3. Após atualizar a tabela, rode novamente o script e as saídas vão estar em

`.\wx_monitoramento_prudencial\saida\`

4. Copie os arquivos de entrada e saída para a pasta do [sharepoint](https://minhaticloud.sharepoint.com/sites/DBMPCCEE) possibilitando rodar novamente no futuro com os dados do passado


























# Monitoramento prudencial

## Links

- Repositório
`git clone git@bitbucket.org:tscher/wx_monitoramento_prudencial.git`

## Como executar o script
Partindo do pressuposto que o script esteja no diretório :
`.\wx_monitoramento_prudencial` 
siga o passo a passo abaixo para executar o script:
1.  Abra o script "monitoramento_prudencial.py" e edite as varáveis "mes_inicial" e "evento" com a data e o evento do mês desejado, lembrando que se o monitoramento estiver antes do dia 9, vai ser rodado com o mês anterior em **AMBAS** variáveis.
2. Baixar uma cópia atualizada da carteira no [glorian](https://raizen-saas001.glorian.com.br/glorian/) utilizando o template "Portifólio (V2)" adicionando a coluna "Descrição do contrato" e coloque o arquivo em: 
`.\wx_monitoramento_prudencial\arquivos\carteiras\` e atualize a variável "pathCarteira" do script com o caminho do novo arquivo baixado
3. Baixe uma cópia do "InfoMercado - Dados Individuais" do mês  [Mercado Mensal - CCEE](https://www.ccee.org.br/dados-e-analises/dados-mercado-mensal) e coloque dentro do diretório `.\wx_monitoramento_prudencial\arquivos\InfoMercado\`
4. É necessário ter uma curva DCide atualizada para o evento atual, geralmente o MATEUS.DIAS2@raizen.com gera o arquivo com os dados disponibilizados pela CCEE. Coloque a planilha do evento no diretório `.\wx_monitoramento_prudencial\arquivos\DCide\` . Caso necessite gerar o arquivo, pegue uma planilha antiga e atualize com os valores atualizados na página do "Monitoramento Prudencial" da CCEE, no bloco "Portfólio". Os dados da curva CONV são obtidos na aba "Vértice" e o restante na aba "Spreads".
5. Após atualizar todos os dados, rode o script:
```python .\monitoramento_prudencial.py```
6. Caso não for possível mapear todas as unidade com os dados do infocee, uma mensagem de erro será informada pedindo para atualizar a o arquivo `.\wx_monitoramento_prudencial\arquivos\InfoMercado\contrapartes_faltantes_yyyymm00x.xlsx`, atualize a coluna "Sigla do Agente" para todos as unidades. Você pode simplesmente deixar o nome do "Nome Empresarial do Agente" sem o CNPJ, para isso, você pode utilizar a formula:
`=SEERRO(EXT.TEXTO(B2; PROCURAR("-"; B2; PROCURAR("-"; B2) + 1) + 1; NÚM.CARACT(B2) - PROCURAR("-"; B2; PROCURAR("-"; B2) + 1)); "")`
7. Após atualizar a tabela, rode novamente o script e as saídas vão estar em
`.\wx_monitoramento_prudencial\saida\`
8. Copie os arquivos de entrada e saída para a pasta do [sharepoint](https://minhaticloud.sharepoint.com/sites/DBMPCCEE) possibilitando rodar novamente no futuro com os dados do passado

## Como pegar a curva DCid
Script para colar no console e pegar a curva de forma automatizada 
```
// Obter a data atual
const currentDate = new Date();
const formattedDate = currentDate.toISOString().slice(0, 10); // Formato: AAAA-MM-DD

// Conteúdo do arquivo CSV (exemplo)
const elementos = document.querySelectorAll("[id^='mat-input-']");
lista_ids = {}
lista_ids['Preço SE/CO CONV'] 	= [8, 9, 10, 11, 12, 13, 14]
lista_ids['SUL'] 				= [92, 93, 94, 95, 96, 97, 98]
lista_ids['SE'] 				= [ 99, 100, 101, 102, 103, 104, 105]
lista_ids['NE'] 				= [106, 107, 108, 109, 110, 111, 112]
lista_ids['NORTE'] 				= [113, 114, 115, 116, 117, 118, 119]
lista_ids['CONV'] 				= [120, 121, 122, 123, 124, 125, 126]
lista_ids['I0'] 				= [127, 128, 129, 130, 131, 132, 133]
lista_ids['I1'] 				= [134, 135, 136, 137, 138, 139, 140]
lista_ids['I5 (CQ/INE)'] 		= [141, 142, 143, 144, 145, 146, 147]
lista_ids['I8'] 				= [ 148, 149, 150, 151, 152, 153, 154]

var valores = '\tM+0\tM+1\tM+2\tM+3\tM+4\tM+5\tM+6\n'
for (let variavel in lista_ids ){
	valores += variavel + '\t'
	for (let posicao_elemento of lista_ids[variavel]) {
		const element = elementos[posicao_elemento]
		const valor = parseFloat(element.value.replace('R$ ','').replace(',','.'));
		valores += (valor + '\t').replace(".",",")
	}
	valores += '\n'
}

// Criar um blob com o conteúdo do CSV
const blob = new Blob([valores], { type: 'text/csv;charset=utf-8;' });

// Criar um link para download
const downloadLink = document.createElement("a");
downloadLink.href = URL.createObjectURL(blob);
downloadLink.setAttribute('download', `dados_${formattedDate}.csv`);

// Simular um clique no link para iniciar o download
document.body.appendChild(downloadLink);
downloadLink.click();
document.body.removeChild(downloadLink);
