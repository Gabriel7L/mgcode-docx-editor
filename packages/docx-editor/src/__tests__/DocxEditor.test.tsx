import { createRef } from 'react';
import { act, fireEvent, render, screen, waitFor } from '@testing-library/react';
import userEvent from '@testing-library/user-event';
import mammoth from 'mammoth';
import { createTheme, ThemeProvider } from '@mui/material/styles';
import DocxEditor from '../DocxEditor';
import { createSpacerElement, PAGE_SPACER_ATTR } from '../docx/pagination';
import { DocxEditorHandle } from '../types';

describe('DocxEditor (componente)', () => {
  test('save() serializa o modelo atual para um .docx com o texto do corpo', async () => {
    const ref = createRef<DocxEditorHandle>();
    render(
      <DocxEditor
        ref={ref}
        document={{ body: '<p>Paciente: {{patientName}}</p>' }}
        mode="editing"
      />
    );

    const buf = await ref.current!.save();
    expect(buf.byteLength).toBeGreaterThan(0);

    const { value: text } = await mammoth.extractRawText({
      buffer: Buffer.from(buf),
    });
    expect(text).toContain('Paciente:');
    expect(text).toContain('{{patientName}}');
  });

  test('renderiza o conteudo do corpo do modelo na area editavel', () => {
    render(
      <DocxEditor document={{ body: '<p>Conteudo visivel</p>' }} mode="editing" />
    );
    expect(screen.getByText('Conteudo visivel')).toBeInTheDocument();
  });

  test('inserir variavel adiciona o placeholder {{...}} ao corpo', async () => {
    const user = userEvent.setup();
    const ref = createRef<DocxEditorHandle>();
    render(
      <DocxEditor
        ref={ref}
        document={{ body: '<p>Paciente: </p>', variables: ['patientName'] }}
        mode="editing"
        showToolbar
      />
    );

    await user.click(screen.getByRole('button', { name: /variável/i }));
    await user.click(screen.getByRole('menuitem', { name: /patientName/i }));

    await waitFor(() =>
      expect(ref.current!.getModel().body).toContain('{{patientName}}')
    );
  });

  test('inserir tabela pela toolbar adiciona uma tabela 2x3 ao corpo', async () => {
    const user = userEvent.setup();
    const ref = createRef<DocxEditorHandle>();
    render(
      <DocxEditor
        ref={ref}
        document={{ body: '<p>conteudo</p>' }}
        mode="editing"
        showToolbar
      />
    );

    await user.click(screen.getByRole('button', { name: 'Inserir tabela' }));
    await user.click(screen.getByRole('button', { name: 'Tabela 2 x 3' }));

    await waitFor(() => {
      const model = ref.current!.getModel();
      const parsed = document.createElement('div');
      parsed.innerHTML = model.body;
      const table = parsed.querySelector('table');
      expect(table).not.toBeNull();
      expect(table!.querySelectorAll('tr').length).toBe(2);
      table!.querySelectorAll('tr').forEach((tr) => {
        expect(tr.querySelectorAll('td').length).toBe(3);
      });
    });
  });

  test('insertVariable() no ref adiciona o placeholder {{...}} ao corpo sem usar a toolbar', async () => {
    const ref = createRef<DocxEditorHandle>();
    render(
      <DocxEditor
        ref={ref}
        document={{ body: '<p>Paciente: </p>', variables: ['patientName'] }}
        mode="editing"
      />
    );

    act(() => {
      ref.current!.insertVariable('patientName');
    });

    await waitFor(() =>
      expect(ref.current!.getModel().body).toContain('{{patientName}}')
    );
  });

  test('o editor permanece no tema claro mesmo dentro de um ThemeProvider escuro', () => {
    const darkTheme = createTheme({ palette: { mode: 'dark' } });
    const { container } = render(
      <ThemeProvider theme={darkTheme}>
        <DocxEditor document={{ body: '<p>conteudo</p>' }} mode="editing" />
      </ThemeProvider>
    );

    const page = container.querySelector('[data-page-index="0"]');
    expect(page).not.toBeNull();
    expect(getComputedStyle(page as Element).backgroundColor).toBe(
      'rgb(255, 255, 255)'
    );
  });

  test('o texto digitado no corpo comeca sempre em preto, mesmo dentro de um ThemeProvider escuro', () => {
    const darkTheme = createTheme({ palette: { mode: 'dark' } });
    render(
      <ThemeProvider theme={darkTheme}>
        <DocxEditor document={{ body: '<p>conteudo</p>' }} mode="editing" />
      </ThemeProvider>
    );

    const body = screen.getByLabelText('Corpo do documento');
    expect(getComputedStyle(body).color).toBe('rgb(0, 0, 0)');
  });

  test('texto novo adicionado ao corpo ganha cor explicita mesmo com CSS hostil do app anfitriao, e o modelo exportavel reflete a mesma cor', () => {
    const style = document.createElement('style');
    style.innerHTML = 'p, div, span { color: white; }';
    document.head.appendChild(style);

    try {
      const ref = createRef<DocxEditorHandle>();
      render(
        <DocxEditor
          ref={ref}
          document={{ body: '<p>existente</p>' }}
          mode="editing"
        />
      );

      const body = screen.getByLabelText('Corpo do documento');
      // Simula o que o browser produz ao pressionar Enter e digitar uma nova
      // linha: um novo <p> sem nenhum estilo (o navegador nao herda a cor do
      // paragrafo anterior automaticamente para um bloco novo).
      const newParagraph = document.createElement('p');
      newParagraph.textContent = 'novo texto';
      body.appendChild(newParagraph);
      fireEvent.input(body);

      // Um unico span, carregando cor E tamanho de fonte explicitos (nao dois
      // spans aninhados, um por propriedade).
      expect(newParagraph.querySelectorAll('span').length).toBe(1);
      const newSpan = newParagraph.querySelector('span');
      expect(newSpan).not.toBeNull();
      expect(getComputedStyle(newSpan as Element).color).toBe('rgb(0, 0, 0)');
      expect((newSpan as HTMLElement).style.fontSize).toBe('11pt');

      // Reparseia o HTML exportavel (o que realmente vai pro .docx) num
      // elemento desconectado do documento, pra checar a cor computada sem
      // depender de como o CSSOM serializou o atributo style.
      const model = ref.current!.getModel();
      const parsed = document.createElement('div');
      parsed.innerHTML = model.body;
      const exportedSpan = Array.from(parsed.querySelectorAll('span')).find(
        (s) => s.textContent === 'novo texto'
      );
      expect(exportedSpan).not.toBeUndefined();
      expect(getComputedStyle(exportedSpan as Element).color).toBe(
        'rgb(0, 0, 0)'
      );
      expect((exportedSpan as HTMLElement).style.fontSize).toBe('11pt');
    } finally {
      document.head.removeChild(style);
    }
  });

  test('primeiro texto digitado num documento em branco (sem nenhum <p> ainda) vira um <p> com cor e tamanho de fonte explicitos, nao um span solto', () => {
    const ref = createRef<DocxEditorHandle>();
    render(<DocxEditor ref={ref} document={{ body: '' }} mode="editing" />);

    const body = screen.getByLabelText('Corpo do documento');
    // Simula o que o browser real produz ao digitar o primeiro caractere num
    // contentEditable vazio: um no de texto solto, filho direto da regiao,
    // sem nenhum <p> envolvendo (diferente do caso de "Enter" que ja cria um
    // <p> novo, coberto pelo teste anterior).
    body.appendChild(document.createTextNode('novo texto'));
    fireEvent.input(body);

    expect(body.querySelectorAll('span').length).toBe(0);
    const paragraphs = body.querySelectorAll('p');
    expect(paragraphs.length).toBe(1);
    const p = paragraphs[0] as HTMLElement;
    expect(getComputedStyle(p).color).toBe('rgb(0, 0, 0)');
    expect(p.style.fontSize).toBe('11pt');

    const model = ref.current!.getModel();
    const parsed = document.createElement('div');
    parsed.innerHTML = model.body;
    expect(parsed.querySelectorAll('span').length).toBe(0);
    const exportedP = Array.from(parsed.querySelectorAll('p')).find(
      (el) => el.textContent === 'novo texto'
    );
    expect(exportedP).not.toBeUndefined();
    expect((exportedP as HTMLElement).style.fontSize).toBe('11pt');
  });

  test('paragrafo importado sem cor explicita ja sai do render inicial com cor explicita no modelo, mesmo com CSS hostil do app anfitriao', () => {
    const style = document.createElement('style');
    style.innerHTML = 'p, div, span { color: white; }';
    document.head.appendChild(style);

    try {
      const ref = createRef<DocxEditorHandle>();
      render(
        <DocxEditor
          ref={ref}
          document={{ body: '<p>importado sem estilo</p>' }}
          mode="editing"
        />
      );

      const model = ref.current!.getModel();
      const parsed = document.createElement('div');
      parsed.innerHTML = model.body;
      expect(parsed.querySelectorAll('span').length).toBe(1);
      const exportedSpan = parsed.querySelector('span');
      expect(exportedSpan).not.toBeNull();
      expect(exportedSpan!.textContent).toBe('importado sem estilo');
      expect(getComputedStyle(exportedSpan as Element).color).toBe(
        'rgb(0, 0, 0)'
      );
      expect((exportedSpan as HTMLElement).style.fontSize).toBe('11pt');
    } finally {
      document.head.removeChild(style);
    }
  });

  test('getModel() nao inclui os espacadores de paginacao no corpo', () => {
    const ref = createRef<DocxEditorHandle>();
    render(
      <DocxEditor
        ref={ref}
        document={{ body: '<p>primeira pagina</p><p>segunda pagina</p>' }}
        mode="editing"
      />
    );

    // Simula o que a paginação faz no browser: injeta um espaçador real entre blocos.
    const body = screen.getByLabelText('Corpo do documento');
    body.insertBefore(createSpacerElement(120), body.lastElementChild);

    // A paginação não pode deixar rastro nenhum no modelo salvo (verificado
    // estruturalmente, sem depender de como a cor explícita foi serializada).
    const model = ref.current!.getModel();
    expect(model.body).not.toContain(PAGE_SPACER_ATTR);
    expect(model.body.match(/<p>/g)).toHaveLength(2);
    const parsed = document.createElement('div');
    parsed.innerHTML = model.body;
    expect(parsed.textContent).toBe('primeira paginasegunda pagina');
  });

  test('cor customizada aplicada via toolbar (foreColor) nao e sobrescrita para preto no editor', () => {
    const ref = createRef<DocxEditorHandle>();
    render(
      <DocxEditor
        ref={ref}
        document={{ body: '<p>ola</p>' }}
        mode="editing"
      />
    );

    const body = screen.getByLabelText('Corpo do documento');
    // Simula o resultado de document.execCommand('foreColor', ...): um span
    // com cor inline explicita envolvendo o texto (jsdom nao implementa
    // execCommand de verdade, ver CLAUDE.md).
    const coloredSpan = document.createElement('span');
    coloredSpan.style.color = 'rgb(255, 0, 0)';
    coloredSpan.textContent = 'vermelho';
    body.querySelector('p')!.appendChild(coloredSpan);
    fireEvent.input(body);

    expect(getComputedStyle(coloredSpan).color).toBe('rgb(255, 0, 0)');
  });

  test('tamanho de fonte alterado na toolbar vira o default do texto novo digitado', async () => {
    // jsdom nao implementa execCommand (ver CLAUDE.md); o clique real no botao
    // "+" da toolbar passa por setFontSize -> document.execCommand, entao
    // precisa do mesmo stub no-op usado em editorCommands.test.ts.
    const originalExecCommand = document.execCommand;
    document.execCommand = (() => false) as typeof document.execCommand;

    try {
      const user = userEvent.setup();
      render(
        <DocxEditor
          document={{ body: '<p>ola</p>' }}
          mode="editing"
          showToolbar
        />
      );

      await user.click(screen.getByRole('button', { name: 'Aumentar fonte' }));

      const body = screen.getByLabelText('Corpo do documento');
      const newParagraph = document.createElement('p');
      newParagraph.textContent = 'novo texto';
      body.appendChild(newParagraph);
      fireEvent.input(body);

      const newSpan = newParagraph.querySelector('span');
      expect(newSpan).not.toBeNull();
      expect((newSpan as HTMLElement).style.fontSize).toBe('12pt');
    } finally {
      document.execCommand = originalExecCommand;
    }
  });

  test('focar o cabeçalho/rodapé mostra a etiqueta de edição; focar o corpo esconde', async () => {
    const user = userEvent.setup();
    render(
      <DocxEditor
        document={{ header: '<p>Topo</p>', body: '<p>meio</p>', footer: '<p>Base</p>' }}
        mode="editing"
      />
    );

    // Sem foco: nenhuma etiqueta visível.
    expect(screen.queryByText('Cabeçalho')).not.toBeInTheDocument();
    expect(screen.queryByText('Rodapé')).not.toBeInTheDocument();

    await user.click(screen.getByLabelText('Cabeçalho'));
    expect(screen.getByText('Cabeçalho')).toBeInTheDocument();
    expect(screen.queryByText('Rodapé')).not.toBeInTheDocument();

    await user.click(screen.getByLabelText('Rodapé'));
    expect(screen.getByText('Rodapé')).toBeInTheDocument();
    expect(screen.queryByText('Cabeçalho')).not.toBeInTheDocument();

    await user.click(screen.getByLabelText('Corpo do documento'));
    expect(screen.queryByText('Cabeçalho')).not.toBeInTheDocument();
    expect(screen.queryByText('Rodapé')).not.toBeInTheDocument();
  });

  test('menu Variável insere os campos de página no rodapé como tokens contíguos', async () => {
    const user = userEvent.setup();
    const ref = createRef<DocxEditorHandle>();
    render(
      <DocxEditor
        ref={ref}
        document={{ body: '<p>corpo</p>', footer: '<p>Página </p>' }}
        mode="editing"
        showToolbar
      />
    );

    await user.click(screen.getByLabelText('Rodapé'));
    await user.click(screen.getByRole('button', { name: /variável/i }));
    await user.click(screen.getByRole('menuitem', { name: /nº da página/i }));
    await waitFor(() =>
      expect(ref.current!.getModel().footer).toContain('[[PAGINA]]')
    );

    await user.click(screen.getByLabelText('Rodapé'));
    await user.click(screen.getByRole('button', { name: /variável/i }));
    await user.click(screen.getByRole('menuitem', { name: /total de páginas/i }));
    await waitFor(() =>
      expect(ref.current!.getModel().footer).toContain('[[TOTAL_PAGINAS]]')
    );
  });

  const PNG_1PX =
    'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==';

  test('clicar numa imagem mostra a moldura de resize com 4 alças; clicar fora esconde', async () => {
    const user = userEvent.setup();
    render(
      <DocxEditor
        document={{
          body: `<p>texto ao lado</p><img src="data:image/png;base64,${PNG_1PX}" alt="logo">`,
        }}
        mode="editing"
      />
    );

    expect(screen.queryByTestId('image-resize-frame')).not.toBeInTheDocument();

    await user.click(screen.getByAltText('logo'));
    expect(screen.getByTestId('image-resize-frame')).toBeInTheDocument();
    expect(screen.getAllByTestId('image-resize-handle')).toHaveLength(4);

    await user.click(screen.getByText('texto ao lado'));
    expect(screen.queryByTestId('image-resize-frame')).not.toBeInTheDocument();
  });

  test('mode="viewing" não permite selecionar imagem para resize', async () => {
    const user = userEvent.setup();
    render(
      <DocxEditor
        document={{
          body: `<img src="data:image/png;base64,${PNG_1PX}" alt="logo">`,
        }}
        mode="viewing"
      />
    );

    await user.click(screen.getByAltText('logo'));
    expect(screen.queryByTestId('image-resize-frame')).not.toBeInTheDocument();
  });

  test('mode="viewing" torna a area nao editavel', () => {
    render(
      <DocxEditor document={{ body: '<p>somente leitura</p>' }} mode="viewing" />
    );
    const region = screen.getByText('somente leitura').closest('[contenteditable]');
    expect(region).toHaveAttribute('contenteditable', 'false');
  });
});
