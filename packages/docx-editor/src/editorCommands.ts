/**
 * Comandos de edição sobre regiões contentEditable.
 *
 * Usa document.execCommand (depreciado, porém suportado em todos os browsers
 * atuais) por ser o caminho pragmático para um editor "do zero" sem framework
 * de edição. A inserção de variável usa a Range API diretamente para ser
 * determinística (e testável fora de browser real).
 */

/** Executa um comando de formatação, preferindo estilos inline (CSS). */
export function execFormat(command: string, value?: string): void {
  document.execCommand('styleWithCSS', false, 'true');
  document.execCommand(command, false, value);
}

/**
 * Aplica tamanho de fonte em pt à seleção.
 * execCommand('fontSize') só aceita os tamanhos legados 1..7, então usamos o
 * valor 7 como marcador e trocamos os <font size="7"> gerados por spans com
 * font-size real em pt.
 *
 * A troca precisa substituir a TAG inteira (não só o atributo `size`): a
 * @turbodocx/html-to-docx (usada na exportação, ver `docx/generate.ts`) não
 * reconhece o elemento `<font>` e descarta silenciosamente seu conteúdo (texto
 * e formatação) ao gerar o .docx — só um `<font style="font-size:...">` sem
 * o `size` já é o suficiente pra perder o texto na exportação.
 */
export function setFontSize(region: HTMLElement, pt: number): void {
  document.execCommand('styleWithCSS', false, 'false');
  document.execCommand('fontSize', false, '7');
  const marked = region.querySelectorAll('font[size="7"]');
  marked.forEach((el) => {
    const span = document.createElement('span');
    span.style.fontSize = `${pt}pt`;
    while (el.firstChild) span.appendChild(el.firstChild);
    el.replaceWith(span);
  });
}

/** Aplica família de fonte à seleção. */
export function setFontFamily(family: string): void {
  document.execCommand('styleWithCSS', false, 'true');
  document.execCommand('fontName', false, family);
}

/** Cor e tamanho de fonte a aplicar em texto sem nenhum dos dois explícito. */
export interface ExplicitTextStyleDefaults {
  color: string;
  /** Ex.: `"11pt"` — mesma unidade usada por {@link setFontSize}. */
  fontSize: string;
}

/**
 * Sobe de um nó até (e incluindo) `region` verificando, para cada propriedade
 * (cor, tamanho de fonte), se algum ancestral já a define inline. Só considera
 * o atributo `style` inline — o atributo legado `color=`/`size=` de `<font>`
 * ou estilo vindo de classes CSS não conta como "explícito" aqui (fora de
 * escopo: o editor não gera nenhum dos dois).
 */
function explicitStylesOnAncestors(
  node: Node,
  region: HTMLElement
): { color: boolean; fontSize: boolean } {
  let el: HTMLElement | null = node.parentElement;
  let color = false;
  let fontSize = false;
  while (el) {
    if (!color && el.style.color) color = true;
    if (!fontSize && el.style.fontSize) fontSize = true;
    if (color && fontSize) break;
    if (el === region) break;
    el = el.parentElement;
  }
  return { color, fontSize };
}

/** Tags que já delimitam um bloco/parágrafo próprio dentro da região. */
const BLOCK_TAGS = new Set([
  'P', 'DIV', 'H1', 'H2', 'H3', 'H4', 'H5', 'H6',
  'LI', 'UL', 'OL', 'TABLE', 'TR', 'TD', 'TH',
]);

/**
 * Sobe de `node` até o ancestral mais externo que ainda é filho direto de
 * `region` (ou o próprio `node`, se ele já for filho direto). Usado para
 * decidir se um nó está "solto" na região (sem nenhum bloco/parágrafo
 * envolvendo) mesmo quando envolvido por formatação puramente inline (ex.:
 * `<b>`, `<i>`) aplicada antes de existir qualquer parágrafo.
 */
function outermostAncestorInRegion(node: ChildNode, region: HTMLElement): ChildNode {
  let current = node;
  while (current.parentNode && current.parentNode !== region) {
    current = current.parentNode as unknown as ChildNode;
  }
  return current;
}

/**
 * Garante que todo texto da região tenha cor e tamanho de fonte explícitos
 * inline (próprios ou de um ancestral dentro da região), em vez de depender de
 * herança de CSS.
 *
 * O app anfitrião pode injetar um tema (claro/escuro) cujo CSS global vaza
 * para dentro do editor e faz texto novo parecer branco/invisível, ou cujo
 * tamanho de fonte padrão diverge do que a toolbar mostra — mesmo assim, na
 * exportação (que lê o HTML, não o computed style), esse texto sem estilo
 * inline sai com o padrão do exportador, criando uma divergência entre o que
 * o usuário vê e o que é salvo. Chamar esta função após qualquer edição (ou na
 * importação/montagem inicial) elimina essa divergência: o HTML sempre carrega
 * o estilo que deveria ser exibido.
 *
 * Cada propriedade só é adicionada se estiver mesmo faltando — texto que já
 * tem uma delas explícita (ex.: cor aplicada via `foreColor` na toolbar, ou
 * vinda de importação) preserva essa propriedade; só a que falta é envolvida
 * num novo `<span>`. Quando faltam as duas, um único `<span>` recebe ambas.
 *
 * Exceção: texto (ou formatação puramente inline como `<b>`/`<i>`) sem
 * nenhum bloco/parágrafo ancestral dentro da região — caso do primeiro
 * caractere digitado (ou formatado) num documento em branco, antes de o
 * browser criar o primeiro `<p>` — é promovido a `<p>` (com o estilo no
 * próprio `<p>`) em vez de receber um `<span>`, já que um `<span>` (ou texto
 * cru) direto na região, fora de qualquer parágrafo, não é o que o
 * exportador de `.docx` espera.
 */
export function ensureExplicitTextStyle(
  region: HTMLElement,
  defaults: ExplicitTextStyleDefaults
): void {
  const doc = region.ownerDocument;
  const walker = doc.createTreeWalker(region, NodeFilter.SHOW_TEXT);
  const targets: Text[] = [];
  let node: Node | null;
  while ((node = walker.nextNode())) {
    const text = node as Text;
    if (!text.data.trim()) continue;
    targets.push(text);
  }
  targets.forEach((text) => {
    const found = explicitStylesOnAncestors(text, region);
    if (found.color && found.fontSize) return;

    const root = outermostAncestorInRegion(text, region);
    const hasBlockWrapper =
      root !== text && BLOCK_TAGS.has((root as Element).tagName);

    if (!hasBlockWrapper) {
      // `root` (o proprio no de texto, ou um elemento so de formatacao
      // inline como <b>/<i>) esta direto na regiao, sem nenhum bloco/
      // paragrafo ancestral -- acontece ao digitar (ou aplicar formatacao
      // antes de digitar) num documento em branco, antes de o browser criar
      // o primeiro <p>. Promove `root` a <p> (com o estilo explicito no
      // proprio <p>, preservando a formatacao inline existente dentro dele)
      // em vez de deixa-lo -- ou um <span> ao redor dele -- fora de qualquer
      // paragrafo, o que o exportador de .docx (`docx/generate.ts`) nao espera.
      const p = doc.createElement('p');
      if (!found.color) p.style.color = defaults.color;
      if (!found.fontSize) p.style.fontSize = defaults.fontSize;
      root.replaceWith(p);
      p.appendChild(root);
      return;
    }

    const span = doc.createElement('span');
    if (!found.color) span.style.color = defaults.color;
    if (!found.fontSize) span.style.fontSize = defaults.fontSize;
    text.replaceWith(span);
    span.appendChild(text);
  });
}

/**
 * Mesma garantia de {@link ensureExplicitTextStyle}, mas para uma string HTML
 * solta em vez de um elemento já montado — usada para o header/footer
 * espelhado nas páginas 2+ (`DocxEditor.tsx`), que é HTML puro injetado via
 * `dangerouslySetInnerHTML` e nunca vira uma região `contentEditable` de
 * verdade, então nunca passaria pela normalização feita no `setRef`/`onInput`.
 */
export function ensureExplicitTextStyleInHtml(
  html: string,
  defaults: ExplicitTextStyleDefaults
): string {
  const container = document.createElement('div');
  container.innerHTML = html;
  ensureExplicitTextStyle(container, defaults);
  return container.innerHTML;
}

/**
 * Insere texto (ex.: "{{patientName}}") na região.
 * Se houver uma seleção dentro da região, insere no cursor; caso contrário,
 * anexa ao fim da região.
 */
export function insertTextIntoRegion(region: HTMLElement, text: string): void {
  region.focus();
  const selection = window.getSelection();
  const node = document.createTextNode(text);

  if (
    selection &&
    selection.rangeCount > 0 &&
    selection.anchorNode &&
    region.contains(selection.anchorNode)
  ) {
    const range = selection.getRangeAt(0);
    range.deleteContents();
    range.insertNode(node);
    range.setStartAfter(node);
    range.setEndAfter(node);
    selection.removeAllRanges();
    selection.addRange(range);
  } else {
    region.appendChild(node);
  }
}
