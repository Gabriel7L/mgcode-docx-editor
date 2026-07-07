import mammoth from 'mammoth';
import { DocumentModel } from '../types';

/**
 * Converte um .docx existente num DocumentModel para edição.
 *
 * Limitação conhecida: o mammoth extrai apenas o corpo do documento; cabeçalho
 * e rodapé de arquivos importados de fora não são recuperados (best-effort).
 * Para templates criados pelo próprio editor, o DocumentModel é a fonte de verdade.
 */
export async function bufferToModel(
  buffer: ArrayBuffer
): Promise<DocumentModel> {
  // O build node do mammoth aceita `buffer`; o build browser aceita `arrayBuffer`.
  // `Buffer` só existe no Node, então serve para distinguir os ambientes.
  const input =
    typeof Buffer !== 'undefined'
      ? { buffer: Buffer.from(buffer) }
      : { arrayBuffer: buffer };

  const { value: bodyHtml } = await mammoth.convertToHtml(input as never);

  return {
    body: bodyHtml,
  };
}
