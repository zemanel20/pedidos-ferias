# Pedidos de férias em SharePoint Online

[English](README.md) · [Experimentar a aprovação](https://josegouveiafernandes.com/pt/servicos/spfx/#leave) · [Caso prático](https://josegouveiafernandes.com/pt/casos/pedidos-ferias/)

Criei esta web part SPFx para submeter e analisar pedidos de férias numa página de SharePoint. Cada pedido corresponde a um item da lista. Quando seleciono um pedido pendente, posso aprová-lo ou rejeitá-lo na própria grelha.

![Pedido pendente selecionado na grelha com as opções Aprovar, Rejeitar e Apagar](docs/images/pedidos.png)

Usei nomes e datas fictícios na captura de ecrã. Desenvolvi a grelha e o [formulário de novo pedido](docs/images/novo-pedido.png) em React e Fluent UI.

## Dois casos que testei

- **Um dia de férias a começar hoje.** O seletor de datas devolve a meia-noite. O formulário comparava esse valor com a hora atual e recusava o pedido. Passei a comparar apenas os dias em [pedido.ts](src/webparts/pedidos/pedido.ts).
- **Dois colaboradores com o mesmo nome.** O filtro usa o identificador do utilizador no SharePoint. Uso o Microsoft Graph apenas para obter a fotografia. Se a fotografia falhar, a grelha mostra as iniciais.

## Como testar

Testei a compilação com SPFx 1.20 e Node.js 18.20.8. Os [testes](tests/pedidos.test.cjs) correm localmente sem conta de Microsoft 365.

```sh
npm ci
npm test
npm run build
```

Para experimentar a web part no SharePoint, [configure a lista](docs/architecture.md#lista-de-teste) e crie o pacote.

```sh
npx gulp bundle --ship
npx gulp package-solution --ship
```

Carregue `sharepoint/solution/pedidos.sppkg` no catálogo de aplicações e adicione **Pedidos de férias** a uma página do site de teste.

As permissões da lista controlam o acesso. O exemplo não tem um perfil separado para quem aprova. Quem pode editar um pedido na lista também pode alterar o estado, mesmo no seu próprio pedido.

[José Fernandes](https://josegouveiafernandes.com/pt/) · [LinkedIn](https://www.linkedin.com/in/jose-fernandes00/)

© 2025 José Fernandes. Todos os direitos reservados. A utilização, modificação ou distribuição deste software requer autorização expressa.
