/**
 * @vitest-environment jsdom
 */
import { render, screen } from '@testing-library/react';
import { createTheme, ThemeProvider } from '@mui/material/styles';
import Toolbar from '../Toolbar';

function renderToolbar(theme: ReturnType<typeof createTheme>) {
  return render(
    <ThemeProvider theme={theme}>
      <Toolbar
        variables={[]}
        onCommand={() => {}}
        onFontFamily={() => {}}
        onFontSize={() => {}}
        onFormatBlock={() => {}}
        onColor={() => {}}
        onHighlight={() => {}}
        onLink={() => {}}
        onInsertImage={() => {}}
        onInsertVariable={() => {}}
        onInsertPageField={() => {}}
      />
    </ThemeProvider>
  );
}

describe('Toolbar', () => {
  test('numero do tamanho de fonte entre os botoes -/+ fica sempre preto, mesmo num tema escuro', () => {
    renderToolbar(createTheme({ palette: { mode: 'dark' } }));

    expect(getComputedStyle(screen.getByText('11')).color).toBe(
      'rgb(0, 0, 0)'
    );
  });
});
