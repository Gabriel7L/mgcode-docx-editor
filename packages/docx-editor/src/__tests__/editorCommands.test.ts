/**
 * @vitest-environment jsdom
 */
import { ensureExplicitTextStyle } from '../editorCommands';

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
});
