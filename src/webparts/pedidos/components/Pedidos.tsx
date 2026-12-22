import * as React from 'react';
import {
  DefaultButton,
  DetailsList,
  DetailsRow,
  Dialog,
  DialogFooter,
  IColumn,
  MessageBar,
  MessageBarType,
  PrimaryButton,
  Selection,
  SelectionMode,
  Spinner,
  Stack,
  Text
} from '@fluentui/react';
import type { IPeoplePickerContext } from '@pnp/spfx-controls-react/lib/PeoplePicker';
import type { IPedidosDataProvider } from '../PedidosDataProvider';
import { Coluna, IPedido, pedidosVisiveis } from '../pedido';
import { Colaborador, fotosDaLista, SeletorColaborador } from './Colaborador';
import { NovoPedido } from './NovoPedido';

interface IPedidosProps {
  context: IPeoplePickerContext;
  pedidos: IPedidosDataProvider;
}

type Acao = 'Aprovar' | 'Rejeitar' | 'Apagar';

function data(valor?: string): string {
  return valor ? new Date(valor).toLocaleDateString('pt-PT') : '—';
}

function estado(pedido: IPedido): JSX.Element {
  const cores =
    pedido.Estado === 'Pendente'
      ? ['#fff4ce', '#694100']
      : pedido.Estado === 'Aprovado'
        ? ['#dff6dd', '#145821']
        : pedido.Estado === 'Rejeitado'
          ? ['#fde7e9', '#94141a']
          : ['#f3f2f1', '#323130'];
  return (
    <span
      style={{
        backgroundColor: cores[0],
        color: cores[1],
        padding: '4px 10px',
        borderRadius: 4,
        fontWeight: 600
      }}
    >
      {pedido.Estado || '—'}
    </span>
  );
}

export default function Pedidos({ context, pedidos }: IPedidosProps): JSX.Element {
  const [lista, setLista] = React.useState<IPedido[]>([]);
  const [filtro, setFiltro] = React.useState<number>();
  const [ordem, setOrdem] = React.useState<{ coluna: Coluna; desc: boolean }>({
    coluna: 'Data_Inicio',
    desc: false
  });
  const [idSelecionado, setIdSelecionado] = React.useState<string | number>();
  const [acao, setAcao] = React.useState<Acao>();
  const [novo, setNovo] = React.useState(false);
  const [aGravar, setAGravar] = React.useState(false);
  const [erro, setErro] = React.useState('');
  const [leitura, setLeitura] = React.useState<'a carregar' | 'erro' | 'pronto'>('a carregar');
  const [versao, setVersao] = React.useState(0);

  const obterFoto = React.useMemo(
    () => fotosDaLista(context.msGraphClientFactory),
    [context.msGraphClientFactory]
  );
  const selecao = React.useMemo(() => {
    const s: Selection = new Selection({
      selectionMode: SelectionMode.single,
      onSelectionChanged: () => setIdSelecionado(s.getSelection()[0]?.key)
    });
    return s;
  }, []);

  React.useEffect(() => {
    let ativo = true;
    setLeitura('a carregar');
    pedidos
      .getItems()
      .then((linhas) => {
        if (!ativo) return;
        setLista(linhas);
        setLeitura('pronto');
      })
      .catch(() => {
        if (ativo) setLeitura('erro');
      });
    return () => {
      ativo = false;
    };
  }, [pedidos, versao]);

  const linhas = React.useMemo(
    () => pedidosVisiveis(lista, filtro, ordem.coluna, ordem.desc).map((p) => ({ ...p, key: p.Id })),
    [lista, filtro, ordem]
  );
  const selecionado = linhas.find((p) => p.Id === idSelecionado);

  function recarregar(): void {
    selecao.setAllSelected(false);
    setErro('');
    setNovo(false);
    setVersao((v) => v + 1);
  }

  async function confirmar(): Promise<void> {
    if (!selecionado || !acao || aGravar) return;
    setAGravar(true);
    setErro('');
    try {
      if (acao === 'Apagar') {
        await pedidos.deleteItem(selecionado.Id);
      } else {
        await pedidos.updateEstado(selecionado, acao === 'Aprovar' ? 'Aprovado' : 'Rejeitado');
      }
      recarregar();
    } catch {
      setErro(
        'Não foi possível ' + acao.toLowerCase() + ' o pedido. Atualize a lista antes de tentar novamente.'
      );
    } finally {
      setAcao(undefined);
      setAGravar(false);
    }
  }

  function coluna(
    key: Coluna,
    name: string,
    minWidth: number,
    onRender?: (p: IPedido) => JSX.Element | string
  ): IColumn {
    return {
      key,
      name,
      minWidth,
      onRender,
      fieldName: key,
      isResizable: true,
      isSorted: ordem.coluna === key,
      isSortedDescending: ordem.coluna === key && ordem.desc,
      onColumnClick: () => setOrdem({ coluna: key, desc: ordem.coluna === key && !ordem.desc })
    };
  }

  const colunas = [
    { ...coluna('Id', 'ID', 42), maxWidth: 55 },
    coluna('Colaborador', 'Colaborador', 150, (p) => (
      <Colaborador pessoa={p.Colaborador} obterFoto={obterFoto} />
    )),
    coluna('Data_Inicio', 'Data de início', 132, (p) => data(p.Data_Inicio)),
    coluna('Data_Fim', 'Data de fim', 118, (p) => data(p.Data_Fim)),
    coluna('Estado', 'Estado', 105, estado)
  ];

  return (
    <Stack tokens={{ childrenGap: 16 }}>
      <Stack horizontal wrap verticalAlign="end" tokens={{ childrenGap: 16 }}>
        <PrimaryButton
          text="Novo pedido"
          iconProps={{ iconName: 'Add' }}
          onClick={() => setNovo(true)}
          disabled={leitura !== 'pronto' || aGravar}
        />
        <Stack.Item styles={{ root: { width: 280, maxWidth: '100%' } }}>
          <SeletorColaborador
            context={context}
            label="Filtrar por colaborador"
            onChange={(id) => {
              selecao.setAllSelected(false);
              setFiltro(id);
            }}
          />
        </Stack.Item>
      </Stack>

      {novo && (
        <NovoPedido
          context={context}
          pedidos={pedidos}
          onClose={() => setNovo(false)}
          onCreated={recarregar}
        />
      )}
      {leitura === 'a carregar' && <Spinner label="A carregar os pedidos…" />}
      {(leitura === 'erro' || erro) && (
        <MessageBar
          messageBarType={MessageBarType.error}
          actions={<DefaultButton text="Atualizar" onClick={recarregar} />}
        >
          {erro ||
            'Não foi possível ler a lista Pedidos_de_Ferias. Verifique o nome da lista e as permissões no site.'}
        </MessageBar>
      )}

      {leitura === 'pronto' && selecionado && (
        <Stack horizontal wrap tokens={{ childrenGap: 8 }}>
          {selecionado.Estado === 'Pendente' && (
            <>
              <DefaultButton
                text="Aprovar"
                iconProps={{ iconName: 'CheckMark' }}
                onClick={() => setAcao('Aprovar')}
              />
              <DefaultButton
                text="Rejeitar"
                iconProps={{ iconName: 'Cancel' }}
                onClick={() => setAcao('Rejeitar')}
              />
            </>
          )}
          <DefaultButton text="Apagar" iconProps={{ iconName: 'Delete' }} onClick={() => setAcao('Apagar')} />
        </Stack>
      )}

      {leitura === 'pronto' &&
        (linhas.length ? (
          <div style={{ overflowX: 'auto' }} role="region" aria-label="Pedidos de férias" tabIndex={0}>
            <div style={{ minWidth: 712 }}>
              <DetailsList
                ariaLabelForGrid="Pedidos de férias"
                items={linhas}
                columns={colunas}
                selection={selecao}
                selectionMode={SelectionMode.single}
                selectionPreservedOnEmptyClick
                onRenderRow={(props) =>
                  props ? (
                    <DetailsRow {...props} styles={{ cell: { display: 'flex', alignItems: 'center' } }} />
                  ) : null
                }
                checkButtonAriaLabel="Selecionar pedido"
              />
            </div>
          </div>
        ) : (
          <Text>{filtro === undefined ? 'Ainda não há pedidos.' : 'Este colaborador não tem pedidos.'}</Text>
        ))}

      {acao && selecionado && (
        <Dialog
          hidden={false}
          onDismiss={() => {
            if (!aGravar) setAcao(undefined);
          }}
          modalProps={{ isBlocking: true }}
          dialogContentProps={{
            title: acao + ' o pedido ' + selecionado.Id + '?',
            subText: [
              selecionado.Colaborador?.Title,
              data(selecionado.Data_Inicio) + ' a ' + data(selecionado.Data_Fim)
            ].join(' · ')
          }}
        >
          <DialogFooter>
            <DefaultButton text="Cancelar" disabled={aGravar} onClick={() => setAcao(undefined)} />
            <PrimaryButton text={acao} disabled={aGravar} onClick={confirmar} />
          </DialogFooter>
        </Dialog>
      )}
    </Stack>
  );
}
