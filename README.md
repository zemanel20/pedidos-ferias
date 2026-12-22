# Leave requests in SharePoint Online

[Português](README.pt-PT.md) · [Try the approval screen](https://josegouveiafernandes.com/en/services/spfx/#leave) · [Case study](https://josegouveiafernandes.com/en/case-studies/leave-requests/)

I built this SPFx web part to submit and review leave requests on a SharePoint page. Each request is a list item. Selecting a pending request lets me approve or reject it without opening the list.

![A pending request selected in the Portuguese interface, with actions to approve, reject or delete it](docs/images/pedidos.png)

The screenshot uses fictional names and dates. The [new request form](docs/images/novo-pedido.png) and the grid use React and Fluent UI.

## Two details worth checking

- **One day off, starting today.** The date picker returns midnight. Comparing it with the current time used to rule out today. I now compare calendar days in [pedido.ts](src/webparts/pedidos/pedido.ts).
- **Two employees with the same name.** The filter matches the SharePoint user ID. Microsoft Graph only supplies profile photos. If it can’t return one, the grid shows initials.

## Run the sample

I tested the build with SPFx 1.20 and Node.js 18.20.8. The [tests](tests/pedidos.test.cjs) run locally without a Microsoft 365 account.

```sh
npm ci
npm test
npm run build
```

To try it in SharePoint, [set up the list](docs/architecture.md), then package the web part.

```sh
npx gulp bundle --ship
npx gulp package-solution --ship
```

Deploy `sharepoint/solution/pedidos.sppkg` through your app catalog and add **Pedidos de férias** to a page on the test site.

SharePoint list permissions control access. The sample has no separate approver role. Anyone who can edit a request in the list can change its status, including their own.

[José Fernandes](https://josegouveiafernandes.com/en/) · [LinkedIn](https://www.linkedin.com/in/jose-fernandes00/)

© 2025 José Fernandes. All rights reserved. Use, modification or distribution of this software requires express permission.
