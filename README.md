# Monitoramento prudencial

## Como pegar a curva DCid

```
const elementos = document.querySelectorAll("[id^='mat-input-']");

lista_ids = {}
lista_ids['Preço SE/CO CONV'] 	= [7, 8, 9, 10, 11, 12, 13]
lista_ids['SUL'] 				= [91, 92, 93, 94, 95, 96, 97]
lista_ids['SE'] 				= [98, 99, 100, 101, 102, 103, 104]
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