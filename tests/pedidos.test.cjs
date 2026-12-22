const { test } = require('node:test');
const assert = require('node:assert/strict');
const { prepararPedido, pedidosVisiveis } = require('../temp/test/webparts/pedidos/pedido');
const { PedidosDataProvider } = require('../temp/test/webparts/pedidos/PedidosDataProvider');

const hoje = new Date(2026, 2, 28, 23, 55);
const inicio = new Date(2026, 2, 28);
const fim = new Date(2026, 2, 30);

test('aceita um único dia de férias, mesmo às 23h55 desse dia', () => {
  assert.deepEqual(prepararPedido(4, inicio, inicio, hoje), {
    ColaboradorId: 4,
    Data_Inicio: inicio,
    Data_Fim: inicio,
    Estado: 'Pendente'
  });
  assert.equal(hoje.getHours(), 23);
});

test('mantém os dias escolhidos ao atravessar a mudança da hora em Portugal', () => {
  const pedido = prepararPedido(4, inicio, fim, hoje);
  assert.deepEqual(pedido.Data_Inicio, inicio);
  assert.deepEqual(pedido.Data_Fim, fim);
});

test('exige o identificador do colaborador e as duas datas', () => {
  for (const id of [undefined, 0, -1, NaN, 1.5]) {
    assert.match(prepararPedido(id, inicio, fim, hoje), /colaborador/);
  }
  assert.match(prepararPedido(4, undefined, fim, hoje), /início/);
  assert.match(prepararPedido(4, inicio, new Date('inválida'), hoje), /fim/);
});

test('recusa datas passadas e intervalos invertidos', () => {
  assert.match(prepararPedido(4, new Date(2026, 2, 27), fim, hoje), /hoje/);
  assert.match(prepararPedido(4, fim, inicio, hoje), /data de fim/);
});

const lista = [
  { Id: 14, Colaborador: { Id: 8, Title: 'Rita' }, Data_Inicio: '2026-04-03' },
  { Id: 2, Colaborador: { Id: 7, Title: 'Ana' }, Data_Inicio: '2026-04-01' },
  { Id: 9, Colaborador: { Id: 3, Title: 'Rita' }, Data_Inicio: '2026-04-02' }
];
const ids = (linhas) => linhas.map((p) => p.Id);

test('o filtro distingue dois colaboradores com o mesmo nome', () => {
  assert.deepEqual(ids(pedidosVisiveis(lista, 3, 'Colaborador', false)), [9]);
  assert.deepEqual(pedidosVisiveis(lista, 5, 'Colaborador', false), []);
});

test('ordena por nome, data ou ID sem alterar a lista original', () => {
  assert.deepEqual(ids(pedidosVisiveis(lista, undefined, 'Colaborador', false)), [2, 14, 9]);
  assert.deepEqual(ids(pedidosVisiveis(lista, undefined, 'Data_Inicio', true)), [14, 9, 2]);
  assert.deepEqual(ids(pedidosVisiveis(lista, undefined, 'Id', false)), [2, 9, 14]);
  assert.deepEqual(ids(lista), [14, 2, 9]);
});

function provider(items) {
  return new PedidosDataProvider({
    web: {
      lists: {
        getByTitle(nome) {
          assert.equal(nome, 'Pedidos_de_Ferias');
          return { items };
        }
      }
    }
  });
}

test('lê as páginas seguintes do SharePoint', async () => {
  const origem = provider({
    select() {
      return this;
    },
    expand(campo) {
      assert.equal(campo, 'Colaborador');
      return this;
    },
    top() {
      return this;
    },
    async *[Symbol.asyncIterator]() {
      yield lista.slice(0, 2);
      yield lista.slice(2);
    }
  });
  assert.deepEqual(await origem.getItems(), lista);
});

test('a decisão só altera Estado e só se aplica a pedidos pendentes', async () => {
  const escritas = [];
  const origem = provider({ getById: (id) => ({ update: (campos) => escritas.push([id, campos]) }) });
  const pedido = Object.freeze({ Id: 2, Estado: 'Pendente' });
  await origem.updateEstado(pedido, 'Aprovado');
  await assert.rejects(origem.updateEstado({ Id: 9, Estado: 'Rejeitado' }, 'Aprovado'));
  assert.deepEqual(escritas, [[2, { Estado: 'Aprovado' }]]);
});

test('uma falha de gravação mantém o pedido pendente', async () => {
  const pedido = { Id: 12, Estado: 'Pendente' };
  const origem = provider({
    getById: () => ({
      update: async () => {
        throw new Error('Sem acesso');
      }
    })
  });
  await assert.rejects(origem.updateEstado(pedido, 'Rejeitado'), /Sem acesso/);
  assert.equal(pedido.Estado, 'Pendente');
});
