import * as React from 'react';
import { Persona, PersonaSize } from '@fluentui/react';
import { IPeoplePickerContext, PeoplePicker, PrincipalType } from '@pnp/spfx-controls-react/lib/PeoplePicker';
import type { IPedido } from '../pedido';

interface ISeletorProps {
  context: IPeoplePickerContext;
  label: string;
  required?: boolean;
  disabled?: boolean;
  onChange: (id?: number) => void;
}

export function SeletorColaborador(props: ISeletorProps): JSX.Element {
  return (
    <PeoplePicker
      context={props.context}
      titleText={props.label}
      placeholder="Nome ou email"
      ensureUser
      personSelectionLimit={1}
      principalTypes={[PrincipalType.User]}
      required={props.required}
      disabled={props.disabled}
      onChange={(pessoas) => props.onChange(pessoas.length ? Number(pessoas[0].id) : undefined)}
    />
  );
}

export type ObterFoto = (email: string) => Promise<Blob | undefined>;

export function fotosDaLista(factory: IPeoplePickerContext['msGraphClientFactory']): ObterFoto {
  const fotos = new Map<string, Promise<Blob | undefined>>();

  async function lerFoto(email: string): Promise<Blob | undefined> {
    try {
      const graph = await factory.getClient('3');
      const foto: unknown = await graph.api('/users/' + encodeURIComponent(email) + '/photo/$value').get();
      if (foto instanceof Blob) return foto;
      if (foto instanceof ArrayBuffer) return new Blob([foto], { type: 'image/jpeg' });
    } catch {
      // O colaborador continua identificável pelas iniciais se o Graph não devolver a foto.
    }
  }

  return (email) => {
    const chave = email.trim().toLowerCase();
    const foto = fotos.get(chave) || lerFoto(chave);
    fotos.set(chave, foto);
    return foto;
  };
}

interface IColaboradorProps {
  pessoa: IPedido['Colaborador'];
  obterFoto: ObterFoto;
}

export function Colaborador({ pessoa, obterFoto }: IColaboradorProps): JSX.Element {
  const email = pessoa?.EMail;
  const [imagem, definirImagem] = React.useState<string>();

  React.useEffect(() => {
    let ativo = true;
    let url: string | undefined;
    definirImagem(undefined);
    if (email) {
      obterFoto(email)
        .then((foto) => {
          if (ativo && foto) {
            url = URL.createObjectURL(foto);
            definirImagem(url);
          }
        })
        .catch(() => {
          if (ativo) definirImagem(undefined);
        });
    }
    return () => {
      ativo = false;
      if (url) URL.revokeObjectURL(url);
    };
  }, [email, obterFoto]);

  return pessoa ? (
    <Persona text={pessoa.Title} imageUrl={imagem} size={PersonaSize.size32} />
  ) : (
    <span>—</span>
  );
}
