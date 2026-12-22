import type { SPFI } from '@pnp/sp';
import type { IItems } from '@pnp/sp/items';
import type { Decisao, INovoPedido, IPedido } from './pedido';

export interface IPedidosDataProvider {
  getItems(): Promise<IPedido[]>;
  createItem(pedido: INovoPedido): Promise<void>;
  updateEstado(pedido: IPedido, decisao: Decisao): Promise<void>;
  deleteItem(id: number): Promise<void>;
}

export class PedidosDataProvider implements IPedidosDataProvider {
  public constructor(private readonly sp: SPFI) {}

  private get items(): IItems {
    return this.sp.web.lists.getByTitle('Pedidos_de_Ferias').items;
  }

  public async getItems(): Promise<IPedido[]> {
    const consulta = this.items
      .select(
        'Id',
        'Colaborador/Id',
        'Colaborador/Title',
        'Colaborador/EMail',
        'Data_Inicio',
        'Data_Fim',
        'Estado'
      )
      .expand('Colaborador')
      .top(200);

    const pedidos: IPedido[] = [];
    for await (const pagina of consulta) {
      pedidos.push(...pagina);
    }
    return pedidos;
  }

  public async createItem(pedido: INovoPedido): Promise<void> {
    await this.items.add(pedido);
  }

  public async updateEstado(pedido: IPedido, decisao: Decisao): Promise<void> {
    if (pedido.Estado !== 'Pendente') throw new Error('O pedido já foi decidido.');
    await this.items.getById(pedido.Id).update({ Estado: decisao });
  }

  public async deleteItem(id: number): Promise<void> {
    await this.items.getById(id).delete();
  }
}
