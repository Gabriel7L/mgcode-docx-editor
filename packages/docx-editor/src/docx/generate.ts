import HTMLtoDOCX from '@turbodocx/html-to-docx';
import JSZip from 'jszip';
import { Buffer as BufferPolyfill } from 'buffer';
import { DocumentModel, PageMarginsTwips } from '../types';
import { hasPageFieldTokens, injectPageFields } from './pageFields';

export const DEFAULT_MARGINS: PageMarginsTwips = {
  top: 1440,
  right: 1440,
  bottom: 1440,
  left: 1440,
};

/** Tamanho de página A4 em twips (210 × 297 mm). */
export const PAGE_SIZE_A4_TWIPS = { width: 11906, height: 16838 };

/**
 * A @turbodocx/html-to-docx usa o global `Buffer` do Node para processar
 * imagens base64; o webpack 5 (CRA) não fornece esse global no browser.
 */
function ensureBufferGlobal(): void {
  const g = globalThis as { Buffer?: unknown };
  if (typeof g.Buffer === 'undefined') g.Buffer = BufferPolyfill;
}

export interface GenerateOptions {
  margins?: PageMarginsTwips;
  font?: string;
}

/** Normaliza a saída da lib (ArrayBuffer no Node, Blob no browser) para ArrayBuffer. */
async function toArrayBuffer(
  out: ArrayBuffer | Blob | Uint8Array
): Promise<ArrayBuffer> {
  if (out instanceof ArrayBuffer) return out;
  if (typeof Blob !== 'undefined' && out instanceof Blob) {
    return out.arrayBuffer();
  }
  const u8 = out as Uint8Array;
  return u8.buffer.slice(u8.byteOffset, u8.byteOffset + u8.byteLength) as ArrayBuffer;
}

/** Envolve um fragmento HTML num documento completo, preservando a fonte padrão. */
function wrapBody(bodyHtml: string): string {
  return `<!DOCTYPE html><html><head><meta charset="utf-8"></head><body>${bodyHtml}</body></html>`;
}

/**
 * Serializa um DocumentModel para um .docx (ArrayBuffer).
 * O corpo, o cabeçalho e o rodapé são HTML; os placeholders {{variavel}}
 * permanecem como texto literal para substituição posterior (LibreOffice/docxtemplater).
 */
export async function modelToDocx(
  model: DocumentModel,
  options: GenerateOptions = {}
): Promise<ArrayBuffer> {
  ensureBufferGlobal();
  const margins = options.margins ?? DEFAULT_MARGINS;
  const hasHeader = !!model.header && model.header.trim().length > 0;
  const hasFooter = !!model.footer && model.footer.trim().length > 0;

  const out = await HTMLtoDOCX(
    wrapBody(model.body),
    hasHeader ? model.header! : null,
    {
      header: hasHeader,
      footer: hasFooter,
      margins,
      pageSize: PAGE_SIZE_A4_TWIPS,
      font: options.font ?? 'Arial',
    },
    hasFooter ? model.footer! : null
  );

  const buffer = await toArrayBuffer(out as ArrayBuffer | Blob | Uint8Array);

  // Tokens [[PAGINA]]/[[TOTAL_PAGINAS]] → campos PAGE/NUMPAGES do Word.
  if (!hasPageFieldTokens(model.header) && !hasPageFieldTokens(model.footer)) {
    return buffer;
  }
  const zip = await JSZip.loadAsync(buffer);
  const partNames = Object.keys(zip.files).filter((name) =>
    /^word\/(header|footer)\d*\.xml$/.test(name)
  );
  for (const name of partNames) {
    const xml = await zip.file(name)!.async('string');
    zip.file(name, injectPageFields(xml));
  }
  return zip.generateAsync({ type: 'arraybuffer' });
}
