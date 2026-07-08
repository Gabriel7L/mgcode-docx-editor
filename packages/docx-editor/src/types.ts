export interface DocumentModel {
  /** HTML do cabeçalho fixo (ex.: logo). Opcional. */
  header?: string;
  /** HTML do corpo do documento. Contém os placeholders {{variavel}}. */
  body: string;
  /** HTML do rodapé fixo. Opcional. */
  footer?: string;
  /** Nomes de variáveis disponíveis para inserir (ex.: ["patientName"]). */
  variables?: string[];
}

/** Margens da página em twips (1/1440 pol), como o Word/OOXML espera. */
export interface PageMarginsTwips {
  top: number;
  right: number;
  bottom: number;
  left: number;
}

export type DocxEditorMode = 'editing' | 'viewing';

export interface DocxEditorProps {
  /** Importa um .docx existente (tem precedência sobre `document`). */
  documentBuffer?: ArrayBuffer;
  /** Cria/edita a partir de um modelo estruturado. */
  document?: DocumentModel;
  mode: DocxEditorMode;
  showToolbar?: boolean;
  showRuler?: boolean;
  showZoomControl?: boolean;
}

export interface DocxEditorHandle {
  /** Serializa o conteúdo atual para um .docx (ArrayBuffer). */
  save(): Promise<ArrayBuffer>;
  /** Retorna o modelo atual do editor. */
  getModel(): DocumentModel;
  /** Insere `{{name}}` na posição atual do cursor (ou no corpo, se nada tiver foco). */
  insertVariable(name: string): void;
}
