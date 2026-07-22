/**
 * @vitest-environment jsdom
 */
import {
  setFontSize,
  ensureExplicitTextStyle,
  insertTableIntoRegion,
} from '../editorCommands';

describe('setFontSize', () => {
  beforeEach(() => {
    // jsdom nesta versao nem stuba document.execCommand (lanca "not a
    // function"); setFontSize so usa o resultado dele (os <font size="7">
    // que o browser real produziria), entao um no-op basta pra estes testes,
    // que ja deixam esses elementos pre-inseridos manualmente.
    document.execCommand = (() => false) as typeof document.execCommand;
  });

  test('substitui <font size="7"> por <span style="font-size:...pt">, sem deixar <font> no DOM', () => {
    const region = document.createElement('div');
    // jsdom nao implementa execCommand de verdade (fica no-op); simula o que
    // o browser real produz apos document.execCommand('fontSize', false, '7').
    region.innerHTML = '<p>antes <font size="7">alvo</font> depois</p>';

    setFontSize(region, 14);

    expect(region.querySelector('font')).toBeNull();
    const span = region.querySelector('span');
    expect(span).not.toBeNull();
    expect(span!.style.fontSize).toBe('14pt');
    expect(span!.textContent).toBe('alvo');
    expect(region.textContent).toBe('antes alvo depois');
  });

  test('preserva elementos filhos do <font> (ex.: uma imagem) ao converter para span', () => {
    const region = document.createElement('div');
    region.innerHTML =
      '<p><font size="7"><img src="data:image/png;base64,AAA=" />&nbsp;texto</font></p>';

    setFontSize(region, 5);

    expect(region.querySelector('font')).toBeNull();
    const span = region.querySelector('span');
    expect(span).not.toBeNull();
    expect(span!.style.fontSize).toBe('5pt');
    expect(span!.querySelector('img')).not.toBeNull();
  });

  test('converte multiplos <font size="7"> independentes na mesma regiao', () => {
    const region = document.createElement('div');
    region.innerHTML =
      '<p><font size="7">um</font></p><p><font size="7">dois</font></p>';

    setFontSize(region, 18);

    expect(region.querySelectorAll('font').length).toBe(0);
    const spans = region.querySelectorAll('span');
    expect(spans.length).toBe(2);
    spans.forEach((span) => expect((span as HTMLElement).style.fontSize).toBe('18pt'));
  });
});

describe('ensureExplicitTextStyle', () => {
  const defaults = { color: '#000000', fontSize: '11pt' };

  test('envolve texto sem estilo herdado num unico span com cor e tamanho de fonte explicitos', () => {
    const region = document.createElement('div');
    region.innerHTML = '<p>ola mundo</p>';

    ensureExplicitTextStyle(region, defaults);

    const spans = region.querySelectorAll('p > span');
    expect(spans.length).toBe(1);
    const span = spans[0] as HTMLElement;
    expect(span.style.color).toBe('rgb(0, 0, 0)');
    expect(span.style.fontSize).toBe('11pt');
    expect(region.textContent).toBe('ola mundo');
  });

  test('nao mexe em texto que ja esta dentro de cor E tamanho de fonte explicitos (preserva formatacao customizada)', () => {
    const region = document.createElement('div');
    region.innerHTML =
      '<p><span style="color: red; font-size: 20pt">colorido</span></p>';
    const before = region.innerHTML;

    ensureExplicitTextStyle(region, defaults);

    expect(region.innerHTML).toBe(before);
  });

  test('quando so a cor ja e explicita, completa apenas o tamanho de fonte que falta', () => {
    const region = document.createElement('div');
    region.innerHTML =
      '<p><span style="color: rgb(255, 0, 0)">colorido</span></p>';

    ensureExplicitTextStyle(region, defaults);

    const outer = region.querySelector('p > span') as HTMLElement;
    expect(outer.style.color).toBe('rgb(255, 0, 0)');
    const inner = outer.querySelector('span') as HTMLElement;
    expect(inner).not.toBeNull();
    expect(inner.style.fontSize).toBe('11pt');
    expect(region.textContent).toBe('colorido');
  });

  test('ignora nos de texto so com espaco em branco entre blocos', () => {
    const region = document.createElement('div');
    region.innerHTML = '<p>um</p>\n<p>dois</p>';

    ensureExplicitTextStyle(region, defaults);

    // Um span por paragrafo (texto real) -- o texto so-espaco entre eles nao
    // deve virar um terceiro span.
    expect(region.querySelectorAll('span').length).toBe(2);
    expect(region.textContent).toContain('um');
    expect(region.textContent).toContain('dois');
  });

  test('e idempotente: rodar duas vezes produz o mesmo HTML', () => {
    const region = document.createElement('div');
    region.innerHTML = '<p>texto novo</p>';

    ensureExplicitTextStyle(region, defaults);
    const first = region.innerHTML;
    ensureExplicitTextStyle(region, defaults);

    expect(region.innerHTML).toBe(first);
  });

  test('usa o tamanho de fonte informado nos defaults (reflete o valor atual da toolbar, nao um fixo)', () => {
    const region = document.createElement('div');
    region.innerHTML = '<p>texto</p>';

    ensureExplicitTextStyle(region, { color: '#000000', fontSize: '18pt' });

    const span = region.querySelector('span') as HTMLElement;
    expect(span.style.fontSize).toBe('18pt');
  });

  test('texto solto direto na regiao (documento em branco, sem <p> nenhum) e envolvido num <p> com cor e tamanho de fonte explicitos, nao um span', () => {
    const region = document.createElement('div');
    // Simula o que o browser real produz ao digitar o primeiro caractere num
    // contentEditable vazio: um no de texto solto, filho direto da regiao,
    // sem nenhum <p> envolvendo.
    region.appendChild(document.createTextNode('ola mundo'));

    ensureExplicitTextStyle(region, defaults);

    expect(region.querySelectorAll('span').length).toBe(0);
    const paragraphs = region.querySelectorAll('p');
    expect(paragraphs.length).toBe(1);
    const p = paragraphs[0] as HTMLElement;
    expect(p.style.color).toBe('rgb(0, 0, 0)');
    expect(p.style.fontSize).toBe('11pt');
    expect(region.textContent).toBe('ola mundo');
  });

  test('texto solto direto na regiao: e idempotente (rodar duas vezes produz o mesmo HTML)', () => {
    const region = document.createElement('div');
    region.appendChild(document.createTextNode('ola mundo'));

    ensureExplicitTextStyle(region, defaults);
    const first = region.innerHTML;
    ensureExplicitTextStyle(region, defaults);

    expect(region.innerHTML).toBe(first);
  });

  test('preserva a posicao do cursor apos promover texto solto a <p> (nao reseta pro inicio da regiao)', () => {
    const region = document.createElement('div');
    document.body.appendChild(region);
    try {
      const text = document.createTextNode('a');
      region.appendChild(text);

      // Simula o cursor logo apos o "a" (posicao onde o browser o deixaria
      // apos o usuario ter acabado de digitar esse caractere).
      const selection = window.getSelection()!;
      const range = document.createRange();
      range.setStart(text, 1);
      range.setEnd(text, 1);
      selection.removeAllRanges();
      selection.addRange(range);

      ensureExplicitTextStyle(region, defaults);

      // O mesmo no de texto deve continuar sendo o alvo da selecao, na
      // mesma posicao -- nao pode ter sido resetada pro inicio da regiao
      // (bug: cursor voltando ao inicio a cada tecla, invertendo a ordem
      // do texto digitado).
      expect(selection.anchorNode).toBe(text);
      expect(selection.anchorOffset).toBe(1);
      expect(selection.focusNode).toBe(text);
      expect(selection.focusOffset).toBe(1);
    } finally {
      document.body.removeChild(region);
    }
  });

  test('texto solto envolvido so por formatacao inline (ex.: <b>), sem nenhum <p> ancestral, tambem e promovido a paragrafo (preservando a formatacao)', () => {
    const region = document.createElement('div');
    // Simula o browser aplicando negrito antes de existir qualquer paragrafo
    // (documento em branco): o <b> fica direto na regiao, sem <p>.
    const bold = document.createElement('b');
    bold.textContent = 'texto solto em negrito';
    region.appendChild(bold);

    ensureExplicitTextStyle(region, defaults);

    expect(region.querySelectorAll('span').length).toBe(0);
    const paragraphs = region.querySelectorAll('p');
    expect(paragraphs.length).toBe(1);
    const p = paragraphs[0] as HTMLElement;
    expect(p.style.color).toBe('rgb(0, 0, 0)');
    expect(p.style.fontSize).toBe('11pt');
    expect(p.querySelector('b')?.textContent).toBe('texto solto em negrito');
    expect(region.textContent).toBe('texto solto em negrito');
  });
});

describe('insertTableIntoRegion', () => {
  test('insere uma tabela rows x cols, cada celula com um <p>, seguida de um <p> vazio pra continuar digitando depois da tabela', () => {
    const region = document.createElement('div');
    region.innerHTML = '<p>antes</p>';

    insertTableIntoRegion(region, 2, 3);

    const table = region.querySelector('table');
    expect(table).not.toBeNull();
    const rows = table!.querySelectorAll('tr');
    expect(rows.length).toBe(2);
    rows.forEach((tr) => {
      const cells = tr.querySelectorAll('td');
      expect(cells.length).toBe(3);
      cells.forEach((td) => {
        expect(td.querySelectorAll('p').length).toBe(1);
      });
    });

    // paragrafo vazio logo depois da tabela -- sem ele, ficaria impossivel
    // clicar pra digitar depois da tabela se ela for o ultimo elemento.
    expect(table!.nextElementSibling?.tagName).toBe('P');
  });

  test('tabela e celulas tem borda explicita inline (nao so via CSS do editor, que nao sobrevive na exportacao)', () => {
    const region = document.createElement('div');

    insertTableIntoRegion(region, 1, 2);

    const table = region.querySelector('table') as HTMLElement;
    expect(table.style.borderCollapse).toBe('collapse');
    const cells = region.querySelectorAll('td');
    expect(cells.length).toBe(2);
    cells.forEach((td) => {
      expect((td as HTMLElement).style.border).not.toBe('');
    });
  });

  test('posiciona o cursor na primeira celula apos inserir', () => {
    const region = document.createElement('div');
    document.body.appendChild(region);
    try {
      insertTableIntoRegion(region, 2, 2);

      const selection = window.getSelection()!;
      const firstCellParagraph = region.querySelector('td p');
      expect(selection.anchorNode).toBe(firstCellParagraph);
    } finally {
      document.body.removeChild(region);
    }
  });

  test('insere a tabela logo apos o paragrafo onde esta o cursor, nao sempre no fim da regiao', () => {
    const region = document.createElement('div');
    document.body.appendChild(region);
    try {
      region.innerHTML = '<p>um</p><p>dois</p><p>tres</p>';
      const [, p2, p3] = Array.from(region.querySelectorAll('p'));
      const range = document.createRange();
      range.selectNodeContents(p2);
      range.collapse(false);
      const selection = window.getSelection()!;
      selection.removeAllRanges();
      selection.addRange(range);

      insertTableIntoRegion(region, 1, 1);

      const table = region.querySelector('table')!;
      expect(table.previousElementSibling).toBe(p2);
      expect(table.nextElementSibling?.tagName).toBe('P');
      expect(table.nextElementSibling).not.toBe(p3);
      expect(region.lastElementChild).toBe(p3);
    } finally {
      document.body.removeChild(region);
    }
  });

  test('sem selecao dentro da regiao, anexa a tabela no fim', () => {
    const region = document.createElement('div');
    region.innerHTML = '<p>conteudo</p>';
    window.getSelection()?.removeAllRanges();

    insertTableIntoRegion(region, 1, 1);

    const table = region.querySelector('table')!;
    expect(table.previousElementSibling?.textContent).toBe('conteudo');
  });
});
