/**
 * @vitest-environment jsdom
 */
import { ensureExplicitTextColor } from '../editorCommands';

describe('ensureExplicitTextColor', () => {
  test('envolve texto sem cor herdada em um span com cor explicita', () => {
    const region = document.createElement('div');
    region.innerHTML = '<p>ola mundo</p>';

    ensureExplicitTextColor(region);

    const span = region.querySelector<HTMLElement>('p > span');
    expect(span).not.toBeNull();
    expect(span!.style.color).toBe('rgb(0, 0, 0)');
    expect(region.textContent).toBe('ola mundo');
  });

  test('nao mexe em texto que ja esta dentro de uma cor explicita (preserva cor customizada)', () => {
    const region = document.createElement('div');
    region.innerHTML = '<p><span style="color: red">colorido</span></p>';
    const before = region.innerHTML;

    ensureExplicitTextColor(region);

    expect(region.innerHTML).toBe(before);
  });

  test('ignora nos de texto so com espaco em branco entre blocos', () => {
    const region = document.createElement('div');
    region.innerHTML = '<p>um</p>\n<p>dois</p>';

    ensureExplicitTextColor(region);

    // Um span por paragrafo (texto real) -- o texto so-espaco entre eles nao
    // deve virar um terceiro span.
    expect(region.querySelectorAll('span').length).toBe(2);
    expect(region.textContent).toContain('um');
    expect(region.textContent).toContain('dois');
  });

  test('e idempotente: rodar duas vezes produz o mesmo HTML', () => {
    const region = document.createElement('div');
    region.innerHTML = '<p>texto novo</p>';

    ensureExplicitTextColor(region);
    const first = region.innerHTML;
    ensureExplicitTextColor(region);

    expect(region.innerHTML).toBe(first);
  });
});
