import mammoth from 'mammoth';
import JSZip from 'jszip';
import { DocumentModel } from '../types';
import { restorePageFieldTokens } from './pageFields';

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
    const bodyContent = restorePageFieldTokens(content);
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
      toMammothInput(fakeBuffer) as never
    );
    return value;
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
  const { value: bodyHtml } = await mammoth.convertToHtml(
    toMammothInput(buffer) as never
  );

  const zip = await JSZip.loadAsync(buffer);
  const documentFile = zip.file('word/document.xml');
  const documentRelsFile = zip.file('word/_rels/document.xml.rels');
  if (!documentFile || !documentRelsFile) {
    return { body: bodyHtml };
  }
  const documentXml = await documentFile.async('string');
  const documentRelsXml = await documentRelsFile.async('string');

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
