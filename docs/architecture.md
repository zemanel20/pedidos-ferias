# SharePoint test list

[Português](#lista-de-teste) · [README](../README.md)

Create a list named `Pedidos_de_Ferias` on the same site as the web part. Make the default Title column optional. Create the four columns below using the exact internal names.

| Internal name | Type | Example |
| --- | --- | --- |
| `Colaborador` | Person or Group, one person | Inês Lopes |
| `Data_Inicio` | Date and Time, date only | 7 April 2027 |
| `Data_Fim` | Date and Time, date only | 9 April 2027 |
| `Estado` | Single line of text | Pendente |

Select **Novo pedido** and submit a request. Check that the list item shows `Pendente`. Select the row and choose **Aprovar** or **Rejeitar**. The [PnPjs provider](../src/webparts/pedidos/PedidosDataProvider.ts) writes only the `Estado` field, setting it to `Aprovado` or `Rejeitado`.

The grid reads the list in pages of 200, then sorts and filters in the browser. **Apagar** deletes the selected item after confirmation, regardless of its status. Use test data.

## Lista de teste

Crie a lista `Pedidos_de_Ferias` no site da web part. Torne a coluna Título opcional. Use os nomes internos da tabela acima. Em `Colaborador`, permita apenas uma pessoa. Nas duas datas, escolha a opção «Apenas data». Em `Estado`, use uma linha de texto.

Selecione **Novo pedido** e submeta o formulário. Confirme na lista que o pedido ficou `Pendente`. Selecione a linha e escolha **Aprovar** ou **Rejeitar**. O [código de acesso à lista](../src/webparts/pedidos/PedidosDataProvider.ts) altera apenas a coluna `Estado` para `Aprovado` ou `Rejeitado`.

A grelha lê a lista em páginas de 200 itens. A ordenação e o filtro correm no navegador. **Apagar** elimina o item selecionado após confirmação, qualquer que seja o estado. Use dados de teste.

[Voltar às instruções em português](../README.pt-PT.md)
