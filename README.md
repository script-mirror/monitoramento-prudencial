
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
const elementos = document.querySelectorAll("[id^='mat-input-']");

lista_ids = {}
lista_ids['Preço SE/CO CONV'] 	= [7, 8, 9, 10, 11, 12, 13]
lista_ids['SE'] 				= [91, 92, 93, 94, 95, 96, 97]
lista_ids['SUL'] 				= [98, 99, 100, 101, 102, 103, 104]
lista_ids['NE'] 				= [105, 106, 107, 108, 109, 110, 111]
lista_ids['NORTE'] 				= [112, 113, 114, 115, 116, 117, 118]
lista_ids['CONV'] 				= [119, 120, 121, 122, 123, 124, 125]
lista_ids['I0'] 				= [126, 127, 128, 129, 130, 131, 132]
lista_ids['I1'] 				= [133, 134, 135, 136, 137, 138, 139]
lista_ids['I5 (CQ/INE)'] 		= [140, 141, 142, 143, 144, 145, 146]
lista_ids['I8'] 				= [147, 148, 149, 150, 151, 152, 153]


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

// Ira imprimir valores no console
console.log(valores)
```