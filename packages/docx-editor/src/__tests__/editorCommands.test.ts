/**
 * @vitest-environment jsdom
 */
import { setFontSize, ensureExplicitTextStyle } from '../editorCommands';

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
