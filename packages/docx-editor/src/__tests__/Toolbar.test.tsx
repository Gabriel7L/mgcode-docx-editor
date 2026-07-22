/**
 * @vitest-environment jsdom
 */
import { render, screen } from '@testing-library/react';
import userEvent from '@testing-library/user-event';
import { vi } from 'vitest';
import { createTheme, ThemeProvider } from '@mui/material/styles';
import Toolbar, { ToolbarProps } from '../Toolbar';

function renderToolbar(
  theme: ReturnType<typeof createTheme>,
  overrides: Partial<ToolbarProps> = {}
) {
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
        onInsertTable={() => {}}
        onInsertVariable={() => {}}
        onInsertPageField={() => {}}
        {...overrides}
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

  test('grid de inserir tabela: passar o mouse atualiza o rotulo "linhas x colunas" e clicar confirma esse tamanho', async () => {
    const user = userEvent.setup();
    const onInsertTable = vi.fn();
    renderToolbar(createTheme(), { onInsertTable });

    await user.click(screen.getByRole('button', { name: 'Inserir tabela' }));
    const cell = screen.getByRole('button', { name: 'Tabela 3 x 2' });
    await user.hover(cell);

    expect(screen.getByText('3 x 2')).toBeInTheDocument();

    await user.click(cell);

    expect(onInsertTable).toHaveBeenCalledWith(3, 2);
    // o popover fecha depois de confirmar a escolha.
    expect(
      screen.queryByRole('button', { name: 'Tabela 3 x 2' })
    ).not.toBeInTheDocument();
  });
});
