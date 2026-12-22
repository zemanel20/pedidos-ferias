import * as React from 'react';
import * as ReactDom from 'react-dom';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import { spfi, SPFx } from '@pnp/sp';
import '@pnp/sp/webs';
import '@pnp/sp/lists';
import '@pnp/sp/items';
import { PedidosDataProvider } from './PedidosDataProvider';
import Pedidos from './components/Pedidos';

export default class PedidosWebPart extends BaseClientSideWebPart<Record<string, never>> {
  private pedidos!: PedidosDataProvider;

  protected async onInit(): Promise<void> {
    await super.onInit();
    this.pedidos = new PedidosDataProvider(spfi().using(SPFx(this.context)));
  }

  public render(): void {
    const { msGraphClientFactory, spHttpClient, pageContext } = this.context;
    const context = { absoluteUrl: pageContext.web.absoluteUrl, msGraphClientFactory, spHttpClient };
    ReactDom.render(React.createElement(Pedidos, { context, pedidos: this.pedidos }), this.domElement);
  }

  protected onDispose(): void {
    ReactDom.unmountComponentAtNode(this.domElement);
  }
}
