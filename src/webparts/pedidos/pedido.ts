export type Decisao = 'Aprovado' | 'Rejeitado';
export type Coluna = keyof IPedido;

export interface IPedido {
  Id: number;
  Colaborador?: { Id: number; Title: string; EMail?: string };
  Data_Inicio?: string;
  Data_Fim?: string;
  Estado?: string;
}

export interface INovoPedido {
  ColaboradorId: number;
  Data_Inicio: Date;
  Data_Fim: Date;
  Estado: 'Pendente';
}

function diaLocal(data: Date): Date {
  return new Date(data.getFullYear(), data.getMonth(), data.getDate());
}

export function prepararPedido(
  colaboradorId: number | undefined,
  inicio: Date | undefined,
  fim: Date | undefined,
  hoje: Date = new Date()
): INovoPedido | string {
  if (!colaboradorId || !Number.isInteger(colaboradorId) || colaboradorId < 1) {
    return 'Selecione um colaborador.';
  }
  if (!inicio || isNaN(inicio.getTime())) return 'Indique a data de início.';
  if (!fim || isNaN(fim.getTime())) return 'Indique a data de fim.';

  const primeiroDia = diaLocal(inicio);
  const ultimoDia = diaLocal(fim);
  if (primeiroDia < diaLocal(hoje)) return 'A data de início não pode ser anterior a hoje.';
  if (ultimoDia < primeiroDia) return 'A data de fim não pode ser anterior à data de início.';

  return { ColaboradorId: colaboradorId, Data_Inicio: primeiroDia, Data_Fim: ultimoDia, Estado: 'Pendente' };
}

export function pedidosVisiveis(
  pedidos: readonly IPedido[],
  colaboradorId: number | undefined,
  coluna: Coluna,
  descendente: boolean
): IPedido[] {
  const linhas =
    colaboradorId === undefined
      ? pedidos.slice()
      : pedidos.filter((p) => p.Colaborador?.Id === colaboradorId);

  return linhas.sort((a, b) => {
    let ordem: number;
    if (coluna === 'Id') {
      ordem = a.Id - b.Id;
    } else if (coluna === 'Data_Inicio' || coluna === 'Data_Fim') {
      ordem = (Date.parse(a[coluna] || '') || 0) - (Date.parse(b[coluna] || '') || 0);
    } else {
      const texto = (p: IPedido): string =>
        (coluna === 'Colaborador' ? p.Colaborador?.Title : p.Estado) || '';
      ordem = texto(a).localeCompare(texto(b), 'pt-PT');
    }
    return descendente ? -ordem : ordem;
  });
}
