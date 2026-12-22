import * as React from 'react';
import {
  DatePicker,
  DayOfWeek,
  DefaultButton,
  IDatePickerStrings,
  MessageBar,
  MessageBarType,
  Panel,
  PanelType,
  PrimaryButton,
  Stack,
  Text
} from '@fluentui/react';
import type { IPeoplePickerContext } from '@pnp/spfx-controls-react/lib/PeoplePicker';
import type { IPedidosDataProvider } from '../PedidosDataProvider';
import { prepararPedido } from '../pedido';
import { SeletorColaborador } from './Colaborador';

const calendario: IDatePickerStrings = {
  months: [
    'janeiro',
    'fevereiro',
    'março',
    'abril',
    'maio',
    'junho',
    'julho',
    'agosto',
    'setembro',
    'outubro',
    'novembro',
    'dezembro'
  ],
  shortMonths: ['jan', 'fev', 'mar', 'abr', 'mai', 'jun', 'jul', 'ago', 'set', 'out', 'nov', 'dez'],
  days: ['domingo', 'segunda-feira', 'terça-feira', 'quarta-feira', 'quinta-feira', 'sexta-feira', 'sábado'],
  shortDays: ['D', 'S', 'T', 'Q', 'Q', 'S', 'S'],
  goToToday: 'Hoje',
  prevMonthAriaLabel: 'Mês anterior',
  nextMonthAriaLabel: 'Mês seguinte',
  prevYearAriaLabel: 'Ano anterior',
  nextYearAriaLabel: 'Ano seguinte',
  closeButtonAriaLabel: 'Fechar calendário',
  isRequiredErrorMessage: 'Indique uma data.',
  invalidInputErrorMessage: 'Indique uma data válida.'
};

interface INovoPedidoProps {
  context: IPeoplePickerContext;
  pedidos: IPedidosDataProvider;
  onClose: () => void;
  onCreated: () => void;
}

export function NovoPedido({ context, pedidos, onClose, onCreated }: INovoPedidoProps): JSX.Element {
  const [colaborador, setColaborador] = React.useState<number>();
  const [inicio, setInicio] = React.useState<Date>();
  const [fim, setFim] = React.useState<Date>();
  const [erro, setErro] = React.useState('');
  const [aGravar, setAGravar] = React.useState(false);

  async function submeter(): Promise<void> {
    if (aGravar) return;
    const pedido = prepararPedido(colaborador, inicio, fim);
    if (typeof pedido === 'string') {
      setErro(pedido);
      return;
    }

    setErro('');
    setAGravar(true);
    try {
      await pedidos.createItem(pedido);
    } catch {
      setErro('Não foi possível submeter o pedido. Os dados continuam no formulário.');
      setAGravar(false);
      return;
    }
    onCreated();
  }

  const data = {
    firstDayOfWeek: DayOfWeek.Monday,
    placeholder: 'dd/mm/aaaa',
    formatDate: (valor?: Date): string => valor?.toLocaleDateString('pt-PT') || '',
    strings: calendario,
    isRequired: true,
    textField: { validateOnLoad: false },
    disabled: aGravar
  };

  return (
    <Panel
      isOpen
      type={PanelType.smallFixedFar}
      headerText="Novo pedido de férias"
      closeButtonAriaLabel="Fechar"
      hasCloseButton={!aGravar}
      onDismiss={aGravar ? undefined : onClose}
    >
      <Stack tokens={{ childrenGap: 18, padding: '20px 0' }}>
        <SeletorColaborador
          context={context}
          label="Colaborador"
          required
          disabled={aGravar}
          onChange={(id) => {
            setColaborador(id);
            setErro('');
          }}
        />
        <DatePicker
          {...data}
          label="Data de início"
          value={inicio}
          onSelectDate={(d) => {
            setInicio(d || undefined);
            setErro('');
          }}
        />
        <DatePicker
          {...data}
          label="Data de fim"
          value={fim}
          onSelectDate={(d) => {
            setFim(d || undefined);
            setErro('');
          }}
        />
        <Text>O pedido fica pendente até à aprovação ou rejeição.</Text>
        {erro && <MessageBar messageBarType={MessageBarType.error}>{erro}</MessageBar>}
        <Stack horizontal wrap tokens={{ childrenGap: 8 }}>
          <PrimaryButton
            text={aGravar ? 'A submeter…' : 'Submeter pedido'}
            onClick={submeter}
            disabled={aGravar}
          />
          <DefaultButton text="Cancelar" onClick={onClose} disabled={aGravar} />
        </Stack>
      </Stack>
    </Panel>
  );
}
