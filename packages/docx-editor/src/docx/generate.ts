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
 * A @turbodocx/html-to-docx lê `font-weight`/`text-decoration` diretos num
 * `style=""` (negrito/sublinhado), mas não tem NENHUM tratamento para
 * `font-style` — só reconhece itálico via tag semântica (`<em>`/`<i>`).
 * Como o editor sempre aplica formatação com `styleWithCSS` ligado (ver
 * `editorCommands.ts`), `execCommand('italic')` gera `font-style: italic`
 * num `<span>`, não uma tag semântica — e a lib descarta essa formatação
 * silenciosamente. O mesmo vale para HTML colado de outra origem.
 *
 * Contornamos envolvendo o conteúdo de qualquer elemento com
 * `font-style: italic|oblique` em `<em>`, que a lib já sabe interpretar.
 */
const OPEN_TAG_PATTERN = /<([a-zA-Z][\w-]*)\b([^>]*?)(\/?)>/g;
const STYLE_ATTR_PATTERN = /\sstyle\s*=\s*"([^"]*)"|\sstyle\s*=\s*'([^']*)'/i;
const ITALIC_STYLE_PATTERN = /font-style\s*:\s*(italic|oblique)\b/i;

/**
 * Encontra a tag de fechamento que corresponde à tag de abertura de
 * `tagName` que termina em `fromIndex`, contando profundidade só para o
 * mesmo nome de tag (tags de outros nomes aninhadas dentro não afetam a
 * contagem) — necessário porque a marcação real do editor pode aninhar o
 * mesmo tipo de tag (ex.: `<span>` de itálico contendo um `<span>` de cor).
 */
function findMatchingCloseIndex(
  html: string,
  tagName: string,
  fromIndex: number
): number | null {
  const tagPattern = new RegExp(`<(/?)${tagName}\\b[^>]*?(/?)>`, 'gi');
  tagPattern.lastIndex = fromIndex;
  let depth = 1;
  let match: RegExpExecArray | null;
  while ((match = tagPattern.exec(html))) {
    const isClosing = match[1] === '/';
    const isSelfClosing = match[2] === '/';
    if (isClosing) {
      depth -= 1;
      if (depth === 0) return match.index;
    } else if (!isSelfClosing) {
      depth += 1;
    }
  }
  return null;
}

/** Envolve em `<em>` o conteúdo de cada elemento com itálico direto (`font-style`). */
function wrapItalicElements(html: string): string {
  const insertions: Array<{ pos: number; text: string }> = [];
  let match: RegExpExecArray | null;
  OPEN_TAG_PATTERN.lastIndex = 0;
  while ((match = OPEN_TAG_PATTERN.exec(html))) {
    const [fullMatch, tagName, attrs, selfClosing] = match;
    if (selfClosing === '/') continue;

    const styleMatch = STYLE_ATTR_PATTERN.exec(attrs);
    const styleValue = styleMatch?.[1] ?? styleMatch?.[2];
    if (!styleValue || !ITALIC_STYLE_PATTERN.test(styleValue)) continue;

    const openEnd = match.index + fullMatch.length;
    const closeStart = findMatchingCloseIndex(html, tagName, openEnd);
    if (closeStart === null) continue;

    insertions.push({ pos: openEnd, text: '<em>' });
    insertions.push({ pos: closeStart, text: '</em>' });
  }
  if (insertions.length === 0) return html;

  insertions.sort((a, b) => a.pos - b.pos);
  let result = '';
  let cursor = 0;
  for (const { pos, text } of insertions) {
    result += html.slice(cursor, pos) + text;
    cursor = pos;
  }
  result += html.slice(cursor);
  return result;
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
    wrapBody(wrapItalicElements(model.body)),
    hasHeader ? wrapItalicElements(model.header!) : null,
    {
      header: hasHeader,
      footer: hasFooter,
      margins,
      pageSize: PAGE_SIZE_A4_TWIPS,
      font: options.font ?? 'Arial',
    },
    hasFooter ? wrapItalicElements(model.footer!) : null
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
