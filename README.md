# Conferência de Entregas

Script em Python que compara a lista de **pedidos** com a lista de **entregas** e gera um relatório em Excel com as divergências. A ideia veio da rotina de conferência de mercadorias: conferir item por item na mão é lento e dá margem para erro.

## O que faz

- Lê dois arquivos CSV: pedidos e entregas
- Cruza os dois por pedido e produto
- Classifica cada item:
  - `OK`: quantidade entregue igual à pedida
  - `Faltou`: entregou menos do que o pedido
  - `Sobrou`: entregou mais do que o pedido
  - `Não entregue`: está no pedido, mas não aparece nas entregas
  - `Entregue sem pedido`: foi entregue, mas não estava no pedido
- Gera um Excel com 3 abas (Resumo, Divergências e Todos os itens), com cores por situação

## Tecnologias

Python 3, pandas, openpyxl

## Como rodar

```
pip install -r requirements.txt
python conferir.py
```

O relatório é salvo em `saida/relatorio_divergencias.xlsx`. Para usar outros arquivos:

```
python conferir.py --pedidos meus_pedidos.csv --entregas minhas_entregas.csv
```

## Formato dos arquivos

`pedidos.csv`: `pedido_id, cliente, produto, qtd_pedida`

`entregas.csv`: `pedido_id, produto, qtd_entregue`

A pasta `dados/` tem arquivos de exemplo para testar.

## Estrutura

```
conferir.py       # script principal
dados/            # CSVs de exemplo
requirements.txt
```

## Prints

![Resultado no terminal](terminal.png)
![Planilha gerada](planilha.png)

