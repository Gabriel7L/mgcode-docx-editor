/**
 * Campos de página do Word: o usuário insere tokens literais no editor e,
 * na exportação, eles viram campos nativos (`w:fldSimple`) que o Word e o
 * LibreOffice atualizam sozinhos conforme a paginação real do documento.
 *
 * Os tokens usam `[[...]]` (e não `{{...}}`) para o docxtemplater nunca
 * tentar substituí-los.
 */

export const PAGE_NUMBER_TOKEN = '[[PAGINA]]';
export const TOTAL_PAGES_TOKEN = '[[TOTAL_PAGINAS]]';

const FIELD_BY_TOKEN: ReadonlyArray<{ token: string; instr: string }> = [
  { token: PAGE_NUMBER_TOKEN, instr: 'PAGE' },
  { token: TOTAL_PAGES_TOKEN, instr: 'NUMPAGES' },
];

/** Há algum token de campo de página neste HTML? */
export function hasPageFieldTokens(html: string | undefined): boolean {
  if (!html) return false;
  return FIELD_BY_TOKEN.some(({ token }) => html.includes(token));
}

const W_NAMESPACE =
  'http://schemas.openxmlformats.org/wordprocessingml/2006/main';

/**
 * Casa UM run inteiro por vez. O lazy até o primeiro `</r>` nunca atravessa
 * runs (runs não aninham em OOXML) — é isso que impede o embaralhamento que
 * o regex antigo causava ao "esticar" o grupo do rPr por cima de runs
 * vizinhos (gerava .docx corrompido).
 */
const RUN_PATTERN = /<(w:)?r(?:\s[^>]*)?>[\s\S]*?<\/(?:w:)?r>/g;

type RunPart = { kind: 'text'; value: string } | { kind: 'field'; instr: string };

/** Tokeniza o texto de um run em segmentos de texto e campos, na ordem. */
function splitTextByTokens(text: string): RunPart[] {
  const parts: RunPart[] = [];
  let rest = text;
  while (rest.length > 0) {
    let earliest = -1;
    let found: { token: string; instr: string } | null = null;
    for (const candidate of FIELD_BY_TOKEN) {
      const i = rest.indexOf(candidate.token);
      if (i !== -1 && (earliest === -1 || i < earliest)) {
        earliest = i;
        found = candidate;
      }
    }
    if (!found) {
      parts.push({ kind: 'text', value: rest });
      break;
    }
    if (earliest > 0) parts.push({ kind: 'text', value: rest.slice(0, earliest) });
    parts.push({ kind: 'field', instr: found.instr });
    rest = rest.slice(earliest + found.token.length);
  }
  return parts;
}

/**
 * Reconstrói um run que contém tokens como uma sequência de runs de texto e
 * `fldSimple`, copiando o `rPr` original para que os campos herdem a
 * formatação. Funciona com OOXML prefixado (`<w:r>`) e em namespace default
 * sem prefixo (`<r>`, formato dos header/footer da lib).
 */
function rebuildRun(runXml: string, prefix: string): string {
  const tMatch = runXml.match(/<(?:w:)?t([^>]*)>([\s\S]*?)<\/(?:w:)?t>/);
  if (!tMatch) return runXml;
  const [, tAttrs, text] = tMatch;
  if (!FIELD_BY_TOKEN.some(({ token }) => text.includes(token))) return runXml;

  const rPrMatch = runXml.match(/<(?:w:)?rPr(?:\/>|>[\s\S]*?<\/(?:w:)?rPr>)/);
  const props = rPrMatch ? rPrMatch[0] : '';
  const p = prefix;
  const tOpen = `<${p}t${tAttrs}>`;
  const tClose = `</${p}t>`;
  // Sem prefixo (namespace default), o atributo w:instr exige a declaração
  // de xmlns:w no próprio elemento.
  const nsDecl = p ? '' : ` xmlns:w="${W_NAMESPACE}"`;

  return splitTextByTokens(text)
    .map((part) =>
      part.kind === 'text'
        ? `<${p}r>${props}${tOpen}${part.value}${tClose}</${p}r>`
        : // "1" é o valor em cache exibido até o Word/LibreOffice atualizar o campo.
          `<${p}fldSimple${nsDecl} w:instr=" ${part.instr} ">` +
          `<${p}r>${props}${tOpen}1${tClose}</${p}r></${p}fldSimple>`
    )
    .join('');
}

/** Substitui os tokens por campos PAGE/NUMPAGES num XML de header/footer. */
export function injectPageFields(xml: string): string {
  return xml.replace(RUN_PATTERN, (runXml, prefix: string | undefined) =>
    rebuildRun(runXml, prefix ?? '')
  );
}

/**
 * Casa um `<w:fldSimple>`/`<fldSimple>` inteiro (com o run em cache dentro).
 * O mammoth não reconhece `fldSimple` e não recursa nos filhos de elementos
 * desconhecidos — por isso o campo precisa ser desfeito antes de chegar lá.
 */
const FIELD_SIMPLE_PATTERN =
  /<(?:w:)?fldSimple\b[^>]*\bw:instr="\s*([A-Za-z]+)\s*"[^>]*>([\s\S]*?)<\/(?:w:)?fldSimple>/g;

/**
 * Inverso de `injectPageFields`: troca cada `w:fldSimple` de volta pelo token
 * literal (`[[PAGINA]]`/`[[TOTAL_PAGINAS]]`), preservando o run (e portanto o
 * `rPr`/formatação) que já existia dentro do campo. Usado ao reimportar um
 * .docx, antes de repassar o XML de cabeçalho/rodapé ao mammoth.
 */
export function restorePageFieldTokens(xml: string): string {
  return xml.replace(FIELD_SIMPLE_PATTERN, (whole, instr: string, inner: string) => {
    const field = FIELD_BY_TOKEN.find((f) => f.instr === instr);
    if (!field) return whole;
    return inner.replace(
      /(<(?:w:)?t[^>]*>)[\s\S]*?(<\/(?:w:)?t>)/,
      `$1${field.token}$2`
    );
  });
}
