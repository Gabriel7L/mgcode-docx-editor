import { render, screen } from '@testing-library/react';
import DocxEditor from '../DocxEditor';

describe('DocxEditor (isolamento contra estilos globais da aplicacao anfitria)', () => {
  test('paragrafos do corpo permanecem em preto mesmo com uma regra global hostil de "p, div" definida pela aplicacao anfitria', () => {
    const style = document.createElement('style');
    style.innerHTML = 'p, div { color: white; }';
    document.head.appendChild(style);

    render(<DocxEditor document={{ body: '<p>conteudo</p>' }} mode="editing" />);

    const paragraph = screen.getByText('conteudo');
    expect(getComputedStyle(paragraph).color).toBe('rgb(0, 0, 0)');

    document.head.removeChild(style);
  });
});
