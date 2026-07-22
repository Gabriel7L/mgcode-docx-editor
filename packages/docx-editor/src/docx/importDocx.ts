import mammoth from 'mammoth';
import JSZip from 'jszip';
import { DocumentModel } from '../types';
import {
  DEFAULT_TABLE_CELL_STYLE,
  DEFAULT_TABLE_STYLE,
} from '../editorCommands';
import { restorePageFieldTokens } from './pageFields';
import { emuToPx } from './units';

const WORDPROCESSINGML_NS =
  'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const RELATIONSHIPS_NS =
  'http://schemas.openxmlformats.org/package/2006/relationships';
const HEADER_REL_TYPE =
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships/header';
const FOOTER_REL_TYPE =
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer';

/**
 * O campo "browser" do package.json do mammoth troca `lib/unzip.js` (que só
 * aceita `buffer`) por `browser/unzip.js` (que só aceita `arrayBuffer`) na
 * resolução do bundler — não em runtime. Como apps React empacotadas
 * costumam polyfillar `Buffer` globalmente, checar `typeof Buffer` não é
 * suficiente para saber qual chave o unzip resolvido realmente usa; por
 * isso enviamos as duas.
 */
function toMammothInput(buffer: ArrayBuffer): Record<string, unknown> {
  const input: Record<string, unknown> = { arrayBuffer: buffer };
  if (typeof Buffer !== 'undefined') {
    input.buffer = Buffer.from(buffer);
  }
  return input;
}

/** Casa QUALQUER `<Relationship>`, self-closing ou não. */
const RELATIONSHIP_PATTERN =
  /<Relationship\b[^>]*\/>|<Relationship\b[^>]*>[\s\S]*?<\/Relationship>/g;

/** `Target` costuma vir URL-encoded quando tem espaços/acentos; melhor esforço. */
function decodeTarget(target: string): string {
  try {
    return decodeURIComponent(target);
  } catch {
    return target;
  }
}

/** Resolve um `Target` de relationship (relativo a word/) para um caminho no zip. */
function resolvePartPath(target: string): string {
  const decoded = decodeTarget(target);
  return decoded.startsWith('/') ? decoded.slice(1) : `word/${decoded}`;
}

/** Busca o `Target` do primeiro `<Relationship>` cujo `Id` bate com o informado. */
function findRelationshipTargetById(relsXml: string, id: string): string | null {
  const matches = relsXml.match(RELATIONSHIP_PATTERN) ?? [];
  for (const rel of matches) {
    const idMatch = rel.match(/\sId="([^"]+)"/);
    if (idMatch?.[1] !== id) continue;
    const targetMatch = rel.match(/\sTarget="([^"]+)"/);
    return targetMatch ? targetMatch[1] : null;
  }
  return null;
}

/** Busca o `Target` do primeiro `<Relationship>` do tipo informado (fallback sem `r:id` explícito). */
function findRelationshipTargetByType(relsXml: string, relType: string): string | null {
  const matches = relsXml.match(RELATIONSHIP_PATTERN) ?? [];
  for (const rel of matches) {
    const typeMatch = rel.match(/\sType="([^"]+)"/);
    if (typeMatch?.[1] !== relType) continue;
    const targetMatch = rel.match(/\sTarget="([^"]+)"/);
    if (targetMatch) return targetMatch[1];
  }
  return null;
}

/**
 * Acha o `r:id` do cabeçalho/rodapé "default" em document.xml. Documentos com
 * "primeira página diferente" têm várias `headerReference`/`footerReference`
 * (`w:type="first"|"even"|"default"`) — sem isso, pegaríamos a primeira ao
 * acaso em vez da usada nas páginas normais.
 */
function findDefaultReferenceId(
  documentXml: string,
  tag: 'headerReference' | 'footerReference'
): string | null {
  const tagRegex = new RegExp(`<(?:w:)?${tag}\\b[^>]*/>`, 'g');
  const matches = documentXml.match(tagRegex) ?? [];
  const preferred = matches.find((m) => /w:type="default"/.test(m)) ?? matches[0];
  if (!preferred) return null;
  const idMatch = preferred.match(/\sr:id="([^"]+)"/);
  return idMatch ? idMatch[1] : null;
}

/**
 * Resolve o caminho (no zip) do cabeçalho/rodapé "default" a usar. Primeiro
 * tenta a referência explícita em document.xml (correta mesmo com variantes
 * de primeira página/página par); se não achar nenhuma referência, cai para
 * o primeiro relacionamento do tipo informado (best-effort).
 */
function resolveDefaultPartPath(
  documentXml: string,
  documentRelsXml: string,
  tag: 'headerReference' | 'footerReference',
  relType: string
): string | null {
  const refId = findDefaultReferenceId(documentXml, tag);
  const target = refId
    ? findRelationshipTargetById(documentRelsXml, refId)
    : findRelationshipTargetByType(documentRelsXml, relType);
  return target ? resolvePartPath(target) : null;
}

/**
 * O mammoth só mapeia formatação "semântica" (estilos nomeados do Word) para
 * HTML — alinhamento, cor e fonte diretos/locais (aplicados via toolbar, sem
 * um estilo nomeado por trás, que é como este editor sempre formata) são
 * descartados por design: `w:jc` é lido para `paragraph.alignment` mas nunca
 * emitido no HTML; `w:rFonts`/`w:sz` são lidos para `run.font`/`run.fontSize`
 * mas também nunca emitidos; `w:color` nem chega a ser lido. Sublinhado
 * (`w:u`) É lido para `run.isUnderline`, mas ao contrário de negrito/itálico
 * (que caem em `<strong>`/`<em>` por padrão mesmo sem configuração) não tem
 * nenhuma tag HTML padrão associada — precisa de uma linha de `styleMap`
 * (`u => u`) pra sequer aparecer. Não há opção do mammoth pra ligar nada
 * disso automaticamente.
 *
 * Contornamos com dois mecanismos que a API pública do mammoth já suporta:
 * - `transformDocument` roda sobre a árvore já parseada (onde `alignment` já
 *   existe) e marca cada parágrafo sem `styleId` com um `styleId` sintético;
 * - para cor/fonte/tamanho de fonte, como não entram no HTML de jeito nenhum
 *   (cor nem entra no modelo), precisamos agir ANTES do mammoth ler o XML:
 *   `injectDirectRunStyleRefs` injeta um único `w:rStyle` sintético por run
 *   combinando as propriedades diretas encontradas (sem sobrescrever um
 *   `w:rStyle` já existente) — combinadas num só porque um run só tem UM
 *   `styleId`, então cor+fonte no mesmo run precisam da mesma referência.
 *
 * Em todos os casos, o `styleId` sintético é então resolvido via `styleMap`
 * (que aceita atributos HTML arbitrários, ex. `[style='color: #ff0000']`) —
 * sem precisar tocar em `word/styles.xml`, já que o casamento de `styleId` no
 * mammoth é feito puramente contra o objeto em memória.
 */
const ALIGNMENT_TO_CSS: Record<string, string> = {
  left: 'left',
  center: 'center',
  right: 'right',
  both: 'justify',
  distribute: 'justify',
  // `start`/`end` são valores válidos de `w:jc` (equivalentes a left/right em
  // documentos LTR) usados por alguns geradores além do Word.
  start: 'left',
  end: 'right',
};

const ALIGNMENT_STYLE_MAP_LINES = Object.keys(ALIGNMENT_TO_CSS).map(
  (alignment) =>
    `p.MgAlign${alignment} => p[style='text-align: ${ALIGNMENT_TO_CSS[alignment]}']:fresh`
);

/**
 * Sublinhado (`run.isUnderline`) já é lido pelo mammoth, mas só vira HTML se
 * houver uma linha de `styleMap` pra ele — negrito/itálico têm `<strong>`/
 * `<em>` como fallback embutido no próprio mammoth; sublinhado não tem
 * nenhum fallback.
 */
const UNDERLINE_STYLE_MAP_LINE = 'u => u';

/** `styleMap` completo pra uma chamada do mammoth: linhas estáticas + as geradas para os runs desta parte. */
function directFormattingStyleMap(runStyleMapLines: string[]): string[] {
  return [
    ...ALIGNMENT_STYLE_MAP_LINES,
    UNDERLINE_STYLE_MAP_LINE,
    ...runStyleMapLines,
  ];
}

/** Nó genérico da árvore de documento do mammoth (parágrafo, tabela, célula...). */
interface MammothNode {
  type?: string;
  alignment?: string | null;
  styleId?: string | null;
  children?: MammothNode[];
}

/** `transformDocument`: marca parágrafos com alinhamento direto (sem estilo nomeado) com um styleId sintético. */
function preserveDirectAlignment<T extends MammothNode>(document: T): T {
  const visit = (node: MammothNode | undefined): void => {
    if (!node) return;
    if (
      node.type === 'paragraph' &&
      node.alignment &&
      !node.styleId &&
      ALIGNMENT_TO_CSS[node.alignment]
    ) {
      node.styleId = `MgAlign${node.alignment}`;
    }
    node.children?.forEach(visit);
  };
  visit(document);
  return document;
}

/**
 * `(?:\w+:)?` (em vez de fixar `w:`) porque cabeçalho/rodapé gerados pela
 * @turbodocx/html-to-docx variam o prefixo de namespace: o elemento pode vir
 * sem prefixo (`<r>`, `<rPr>`, `<color>`, namespace default) e o ATRIBUTO
 * `val` costuma vir com um prefixo gerado dinamicamente por elemento (ex.:
 * `<color xmlns:ns3="..." ns3:val="00ff00"/>`) — nunca é estável. O corpo
 * (`word/document.xml`) já usa `w:` em ambos. Aceitar qualquer prefixo (ou
 * nenhum) cobre as três variantes sem precisar resolver namespaces de verdade
 * (mesmo espírito best-effort do resto do arquivo).
 *
 * O `[^>]*>` de uma tag de abertura tipo `<rPr ...>` também bateria com uma
 * `<rPr/>` self-closing (o `/` só seria mais um "atributo" para o regex) — e
 * aí o `[\s\S]*?` do meio vazaria até o PRÓXIMO `</rPr>` real, que pode ser
 * de outro run vários parágrafos à frente. O lookahead negativo garante que
 * só casamos uma tag de abertura de verdade (sem `/` antes do `>`).
 */
const RUN_WITH_PROPERTIES_PATTERN =
  /(<(?:\w+:)?r\b[^>]*>)(\s*<(?:\w+:)?rPr\b(?![^>]*\/>)[^>]*>)([\s\S]*?)(<\/(?:\w+:)?rPr>)/g;
const RUN_COLOR_PATTERN =
  /<(?:\w+:)?color\b[^>]*\s(?:\w+:)?val="([0-9A-Fa-f]{6})"/;
const RUN_FONT_PATTERN =
  /<(?:\w+:)?rFonts\b[^>]*\s(?:\w+:)?ascii="([^"]+)"/;
const RUN_FONT_SIZE_PATTERN = /<(?:\w+:)?sz\b[^>]*\s(?:\w+:)?val="([0-9]+)"/;
const RUN_STYLE_PATTERN = /<(?:\w+:)?rStyle\b/;

/**
 * Injeta um `w:rStyle` sintético (ex.: `MgFmt0`) nos runs com cor/fonte/
 * tamanho de fonte diretos e sem `w:rStyle` próprio, combinando TODAS as
 * propriedades diretas encontradas numa única referência (um run só tem um
 * `styleId`), para o mammoth conseguir "ver" essa formatação via `styleId`
 * (ver comentário acima). Retorna o XML reescrito e as linhas de `styleMap`
 * (uma por combinação distinta de propriedades encontrada).
 */
function injectDirectRunStyleRefs(xml: string): {
  xml: string;
  styleMapLines: string[];
} {
  const idByDeclaration = new Map<string, string>();
  const rewritten = xml.replace(
    RUN_WITH_PROPERTIES_PATTERN,
    (match, openRun, openRPr, rPrContent, closeRPr) => {
      if (RUN_STYLE_PATTERN.test(rPrContent)) return match;

      const declarations: string[] = [];
      const colorMatch = RUN_COLOR_PATTERN.exec(rPrContent);
      if (colorMatch) declarations.push(`color: #${colorMatch[1].toUpperCase()}`);
      const fontMatch = RUN_FONT_PATTERN.exec(rPrContent);
      if (fontMatch) declarations.push(`font-family: "${fontMatch[1]}"`);
      const fontSizeMatch = RUN_FONT_SIZE_PATTERN.exec(rPrContent);
      if (fontSizeMatch) {
        declarations.push(`font-size: ${parseInt(fontSizeMatch[1], 10) / 2}pt`);
      }
      if (declarations.length === 0) return match;

      const declaration = declarations.join('; ');
      let id = idByDeclaration.get(declaration);
      if (!id) {
        id = `MgFmt${idByDeclaration.size}`;
        idByDeclaration.set(declaration, id);
      }
      return `${openRun}${openRPr}<w:rStyle w:val="${id}"/>${rPrContent}${closeRPr}`;
    }
  );
  const styleMapLines = Array.from(
    idByDeclaration,
    ([declaration, id]) => `r.${id} => span[style='${declaration}']`
  );
  return { xml: rewritten, styleMapLines };
}

/**
 * O mammoth descarta o tamanho de exibição das imagens (`wp:extent`) — a
 * `<img>` gerada só tem `src`/`alt`, então o browser renderiza no tamanho
 * natural do arquivo de mídia, perdendo qualquer resize salvo no .docx.
 *
 * Único dado por imagem que o mammoth carrega do XML até o HTML é o texto
 * alternativo (`wp:docPr@descr`, com fallback para `@title`, vira `alt`).
 * Aproveitamos esse canal: antes do mammoth, `injectImageSizeMarkers` anexa
 * ao `descr` um marcador `{mgsz:LxA}` com o tamanho em px lido do
 * `wp:extent`; depois, `applyImageSizeMarkers` move o marcador do `alt` para
 * `style="width/height"` (o mesmo contrato px que o resize do editor grava e
 * a exportação lê de volta para `wp:extent`). Correspondência exata por
 * imagem, sem depender da ordem em que o mammoth as emite.
 *
 * Best-effort na mesma linha do resto do arquivo: cobre `wp:inline` e
 * `wp:anchor` (ambos têm `wp:extent` e `wp:docPr`); drawings sem `wp:docPr`
 * ou sem `wp:extent`, e imagens VML legadas (`w:pict`), ficam sem tamanho.
 */
const DRAWING_PATTERN =
  /<(?:\w+:)?drawing\b[^>]*>[\s\S]*?<\/(?:\w+:)?drawing>/g;
const EXTENT_CX_PATTERN = /<(?:\w+:)?extent\b[^>]*\bcx="(\d+)"/;
const EXTENT_CY_PATTERN = /<(?:\w+:)?extent\b[^>]*\bcy="(\d+)"/;
const DOC_PR_PATTERN = /<(?:\w+:)?docPr\b[^>]*\/?>/;
const DESCR_ATTR_PATTERN = /\sdescr="([^"]*)"/;
const TITLE_ATTR_PATTERN = /\stitle="([^"]*)"/;
const SIZE_MARKER_PATTERN = /\{mgsz:(\d+)x(\d+)\}$/;

/**
 * Anexa `{mgsz:LxA}` ao `descr` de cada `wp:docPr` cujo drawing tem
 * `wp:extent`. Quando o `descr` está ausente/vazio mas há `title`, o marcador
 * é anexado ao valor do `title` — preservando o fallback do mammoth (que só
 * usa `title` quando `descr` é vazio) sem perder o texto alternativo.
 */
function injectImageSizeMarkers(xml: string): string {
  return xml.replace(DRAWING_PATTERN, (drawing) => {
    const cx = EXTENT_CX_PATTERN.exec(drawing);
    const cy = EXTENT_CY_PATTERN.exec(drawing);
    if (!cx || !cy) return drawing;
    const width = emuToPx(parseInt(cx[1], 10));
    const height = emuToPx(parseInt(cy[1], 10));
    if (width <= 0 || height <= 0) return drawing;
    const marker = `{mgsz:${width}x${height}}`;

    return drawing.replace(DOC_PR_PATTERN, (docPr) => {
      const descr = DESCR_ATTR_PATTERN.exec(docPr)?.[1] ?? '';
      const altText =
        descr.trim().length > 0
          ? descr
          : TITLE_ATTR_PATTERN.exec(docPr)?.[1] ?? '';
      const attr = ` descr="${altText}${marker}"`;
      return DESCR_ATTR_PATTERN.test(docPr)
        ? docPr.replace(DESCR_ATTR_PATTERN, () => attr)
        : docPr.replace(/\s*(\/?>)$/, (_m, close) => `${attr}${close}`);
    });
  });
}

/**
 * Converte o marcador `{mgsz:LxA}` deixado no `alt` pelo mammoth em
 * `style="width/height"` na própria `<img>`, restaurando o `alt` original
 * (ou removendo-o, se a imagem não tinha texto alternativo).
 */
function applyImageSizeMarkers(html: string): string {
  return html.replace(/<img\b[^>]*>/g, (img) => {
    const altMatch = /\salt="([^"]*)"/.exec(img);
    const marker = altMatch && SIZE_MARKER_PATTERN.exec(altMatch[1]);
    if (!altMatch || !marker) return img;
    const alt = altMatch[1].slice(0, -marker[0].length);
    const style = ` style="width: ${marker[1]}px; height: ${marker[2]}px;"`;
    return img
      .replace(altMatch[0], alt ? ` alt="${alt}"` : '')
      .replace(/\s*(\/?>)$/, (_m, close) => `${style} ${close}`);
  });
}

/**
 * O mammoth nunca lê `w:tblBorders`/`w:tcBorders` — a propriedade não chega a
 * entrar na árvore do documento (ver `readTableProperties`/`readTableCell` em
 * mammoth/lib/docx/body-reader.js: só capturam styleId/gridSpan/vMerge) nem no
 * conversor HTML (mammoth/lib/document-to-html.js `convertTable`/
 * `convertTableCell` geram `<table>`/`<td>`/`<th>` sem nenhum atributo de
 * estilo, sem hook de `styleMap` como existe pra parágrafo/run). Não há,
 * portanto, borda original pra recuperar — diferente de cor/fonte/alinhamento
 * (contornáveis via `styleMap`, ver comentário de `injectDirectRunStyleRefs`).
 * Em vez disso, aplicamos o mesmo visual padrão que `insertTableIntoRegion`
 * já usa ao criar tabela pela toolbar, pra toda tabela importada não ficar
 * sem nenhuma linha visível.
 */
const TABLE_TAG_PATTERN = /<table\b([^>]*)>/g;
const TABLE_CELL_TAG_PATTERN = /<(td|th)\b([^>]*)>/g;
const STYLE_ATTR_PATTERN = /\sstyle="([^"]*)"/i;

/**
 * Adiciona `defaultStyle` aos atributos de uma tag, mesclando com um `style`
 * já existente em vez de duplicar o atributo (HTML com dois `style` numa
 * mesma tag mantém só o primeiro e descarta o segundo silenciosamente) —
 * mammoth nunca emite `style` em `<table>`/`<td>`/`<th>` hoje, mas isso evita
 * que a borda padrão se perca silenciosamente se um `styleMap` de tabela for
 * adicionado no futuro.
 */
function withDefaultStyle(attrs: string, defaultStyle: string): string {
  const existing = STYLE_ATTR_PATTERN.exec(attrs);
  if (!existing) return `${attrs} style="${defaultStyle}"`;
  const merged = `${existing[1].replace(/;?\s*$/, '')}; ${defaultStyle}`;
  return attrs.replace(STYLE_ATTR_PATTERN, ` style="${merged}"`);
}

function applyDefaultTableStyles(html: string): string {
  return html
    .replace(
      TABLE_TAG_PATTERN,
      (_match, attrs) => `<table${withDefaultStyle(attrs, DEFAULT_TABLE_STYLE)}>`
    )
    .replace(
      TABLE_CELL_TAG_PATTERN,
      (_match, tag, attrs) =>
        `<${tag}${withDefaultStyle(attrs, DEFAULT_TABLE_CELL_STYLE)}>`
    );
}

/** Extrai os atributos (com o espaço à frente) e o conteúdo interno do elemento raiz de um XML OOXML. */
function extractRootElement(xml: string): { attrs: string; content: string } {
  const match = xml.match(
    /^\s*(?:<\?xml[^?]*\?>\s*)?<([\w:.-]+)((?:\s+[^>]*)?)>([\s\S]*)<\/\1>\s*$/
  );
  if (!match) {
    throw new Error('Formato inesperado ao ler cabeçalho/rodapé do .docx.');
  }
  return { attrs: match[2] ?? '', content: match[3] };
}

/**
 * Garante que o namespace WordprocessingML esteja acessível via o prefixo
 * `w:` (usado pelo `<w:document>`/`<w:body>` sintéticos), sem duplicar uma
 * declaração de namespace já presente nos atributos originais da raiz.
 */
function ensureWNamespace(rootAttrs: string): string {
  if (/\bxmlns:w\s*=/.test(rootAttrs)) return rootAttrs;
  return `${rootAttrs} xmlns:w="${WORDPROCESSINGML_NS}"`;
}

/**
 * Converte uma parte de cabeçalho/rodapé (word/header*.xml ou word/footer*.xml)
 * em HTML, reaproveitando o mammoth: troca-se `word/document.xml` (+ seu .rels)
 * do zip por um documento sintético contendo apenas essa parte, apontando para
 * as relações da própria parte — assim imagens embutidas (r:embed) continuam
 * resolvendo para o arquivo de mídia correto e saem como <img src="data:...">.
 *
 * O documento sintético reaproveita TODOS os atributos (namespaces) da raiz
 * original — sejam eles declarados por prefixo, como no Word (`xmlns:w`,
 * `xmlns:r`, `xmlns:a`...), sejam via namespace *default* sem prefixo, como
 * nas partes geradas pela @turbodocx/html-to-docx — só complementando com
 * `xmlns:w` quando a parte não o declarar. O mammoth resolve elementos por
 * URI de namespace, não pelo prefixo literal, então isso cobre as duas
 * convenções.
 *
 * Nunca deixa uma parte malformada ou não reconhecida derrubar a extração —
 * qualquer falha aqui vira `undefined` (o corpo do documento continua saindo
 * normalmente).
 */
async function partToHtml(
  zip: JSZip,
  partPath: string,
  partRelsPath: string
): Promise<string | undefined> {
  try {
    const partFile = zip.file(partPath);
    if (!partFile) return undefined;

    const partXml = await partFile.async('string');
    const { attrs: rootAttrs, content } = extractRootElement(partXml);
    const { xml: bodyContent, styleMapLines } = injectDirectRunStyleRefs(
      injectImageSizeMarkers(restorePageFieldTokens(content))
    );
    const documentAttrs = ensureWNamespace(rootAttrs);
    const fakeDocumentXml =
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      `<w:document${documentAttrs}>` +
      `<w:body>${bodyContent}</w:body></w:document>`;

    const partRelsFile = zip.file(partRelsPath);
    const fakeRelsXml = partRelsFile
      ? await partRelsFile.async('string')
      : `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="${RELATIONSHIPS_NS}"/>`;

    // Mutação sequencial e temporária do MESMO zip: header e footer nunca são
    // processados em paralelo (sempre via `await` em série em `bufferToModel`),
    // então não há risco de uma chamada pisar no document.xml da outra.
    zip.file('word/document.xml', fakeDocumentXml);
    zip.file('word/_rels/document.xml.rels', fakeRelsXml);
    const fakeBuffer = await zip.generateAsync({ type: 'arraybuffer' });

    const { value } = await mammoth.convertToHtml(
      toMammothInput(fakeBuffer) as never,
      {
        transformDocument: preserveDirectAlignment,
        styleMap: directFormattingStyleMap(styleMapLines),
      }
    );
    return applyDefaultTableStyles(applyImageSizeMarkers(value));
  } catch {
    return undefined;
  }
}

/**
 * Converte um .docx existente num DocumentModel para edição.
 *
 * O corpo é extraído diretamente pelo mammoth. Cabeçalho e rodapé (incluindo
 * imagens embutidas) são recuperados a partir das partes OOXML correspondentes
 * (ver `partToHtml`) — funciona tanto para arquivos exportados pelo próprio
 * editor quanto, em base melhor esforço, para .docx de outras origens que usem
 * um cabeçalho/rodapé "default" por seção (sem variação por página par nem
 * múltiplas seções com cabeçalhos diferentes).
 */
export async function bufferToModel(
  buffer: ArrayBuffer
): Promise<DocumentModel> {
  const zip = await JSZip.loadAsync(buffer);
  const documentFile = zip.file('word/document.xml');
  const documentRelsFile = zip.file('word/_rels/document.xml.rels');
  if (!documentFile || !documentRelsFile) {
    const { value: bodyHtml } = await mammoth.convertToHtml(
      toMammothInput(buffer) as never
    );
    return { body: bodyHtml };
  }
  const documentXml = await documentFile.async('string');
  const documentRelsXml = await documentRelsFile.async('string');

  const { xml: colorAwareDocumentXml, styleMapLines } =
    injectDirectRunStyleRefs(injectImageSizeMarkers(documentXml));
  zip.file('word/document.xml', colorAwareDocumentXml);
  const colorAwareBuffer = await zip.generateAsync({ type: 'arraybuffer' });
  zip.file('word/document.xml', documentXml);

  const { value: rawBodyHtml } = await mammoth.convertToHtml(
    toMammothInput(colorAwareBuffer) as never,
    {
      transformDocument: preserveDirectAlignment,
      styleMap: directFormattingStyleMap(styleMapLines),
    }
  );
  const bodyHtml = applyDefaultTableStyles(applyImageSizeMarkers(rawBodyHtml));

  const headerPath = resolveDefaultPartPath(
    documentXml,
    documentRelsXml,
    'headerReference',
    HEADER_REL_TYPE
  );
  const footerPath = resolveDefaultPartPath(
    documentXml,
    documentRelsXml,
    'footerReference',
    FOOTER_REL_TYPE
  );

  const header = headerPath
    ? await partToHtml(zip, headerPath, relsPathFor(headerPath))
    : undefined;
  const footer = footerPath
    ? await partToHtml(zip, footerPath, relsPathFor(footerPath))
    : undefined;

  return {
    body: bodyHtml,
    ...(header !== undefined && { header }),
    ...(footer !== undefined && { footer }),
  };
}

/** Caminho do .rels de uma parte (ex.: "word/header1.xml" -> "word/_rels/header1.xml.rels"). */
function relsPathFor(partPath: string): string {
  const lastSlash = partPath.lastIndexOf('/');
  const dir = partPath.slice(0, lastSlash);
  const filename = partPath.slice(lastSlash + 1);
  return `${dir}/_rels/${filename}.rels`;
}
