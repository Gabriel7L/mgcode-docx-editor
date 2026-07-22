import {
  forwardRef,
  useCallback,
  useEffect,
  useImperativeHandle,
  useRef,
  useState,
  type ChangeEvent,
  type MouseEvent as ReactMouseEvent,
} from 'react';
import { Box, Chip, CircularProgress } from '@mui/material';
import { createTheme, ThemeProvider } from '@mui/material/styles';
import type { SxProps, Theme } from '@mui/material/styles';
import {
  DocumentModel,
  DocxEditorHandle,
  DocxEditorProps,
  PageMarginsTwips,
} from './types';
import { modelToDocx, DEFAULT_MARGINS } from './docx/generate';
import { bufferToModel } from './docx/importDocx';
import {
  computePageLayout,
  createSpacerElement,
  stripPageSpacers,
  BlockBox,
  PAGE_SPACER_ATTR,
} from './docx/pagination';
import { PAGE_NUMBER_TOKEN, TOTAL_PAGES_TOKEN } from './docx/pageFields';
import {
  execFormat,
  setFontFamily as applyFontFamily,
  setFontSize as applyFontSize,
  insertTextIntoRegion,
  insertTableIntoRegion,
  ensureExplicitTextStyle,
  ensureExplicitTextStyleInHtml,
  ExplicitTextStyleDefaults,
} from './editorCommands';
import { twipsToPx } from './docx/units';
import Toolbar from './Toolbar';
import ZoomControl from './ZoomControl';
import Ruler, { ParagraphIndentTwips } from './Ruler';

/** Página A4 em px a 100% (210 × 297 mm a 96dpi). */
const PAGE_WIDTH_PX = 794;
const PAGE_HEIGHT_PX = 1123;
/** Espaço visual entre páginas. */
const PAGE_GAP_PX = 24;
/** Distância do cabeçalho/rodapé até a borda da página (0,5pol, como o Word). */
const HEADER_FOOTER_DISTANCE_PX = 48;

const EMPTY_INDENT: ParagraphIndentTwips = { firstLine: 0, left: 0, right: 0 };

interface RegionElements {
  header?: HTMLDivElement | null;
  body?: HTMLDivElement | null;
  footer?: HTMLDivElement | null;
}

interface EditableRegionProps {
  html: string;
  editable: boolean;
  ariaLabel: string;
  placeholder?: string;
  sx?: SxProps<Theme>;
  styleDefaults: ExplicitTextStyleDefaults;
  onRegister: (el: HTMLDivElement | null) => void;
  onFocus: (el: HTMLDivElement) => void;
  onBlur?: () => void;
  onInput?: () => void;
}

function EditableRegion(props: EditableRegionProps) {
  const setRef = (el: HTMLDivElement | null) => {
    if (el && el.dataset.initialized !== '1') {
      el.innerHTML = props.html;
      ensureExplicitTextStyle(el, props.styleDefaults);
      el.dataset.initialized = '1';
    }
    props.onRegister(el);
  };

  return (
    <Box
      component="div"
      ref={setRef}
      contentEditable={props.editable}
      suppressContentEditableWarning
      onFocus={(e) => props.onFocus(e.currentTarget)}
      onBlur={props.onBlur}
      onInput={(e) => {
        // Ignora eventos disparados no meio de uma composição de IME (ex.:
        // acentos, chinês/japonês/coreano) -- mexer no DOM nesse meio tempo
        // corromperia a sessão de composição em andamento.
        if (e.nativeEvent.isComposing) return;
        props.onInput?.();
      }}
      aria-label={props.ariaLabel}
      data-placeholder={props.placeholder}
      sx={[
        {
          outline: 'none',
          position: 'relative',
          minHeight: 24,
          // Cor-padrão de fallback (não !important): a cor real de cada
          // trecho de texto é garantida de forma explícita e inline por
          // `ensureExplicitTextStyle` (montagem/importação + a cada edição),
          // então esta declaração nunca precisa vencer uma cor customizada
          // (`foreColor` da toolbar) via especificidade -- se vencesse, cor
          // customizada nunca apareceria no editor (ver README).
          color: '#000000',
          '& p': { m: 0 },
          '&:empty::before': {
            content: 'attr(data-placeholder)',
            color: 'text.disabled',
          },
        },
        ...(Array.isArray(props.sx) ? props.sx : props.sx ? [props.sx] : []),
      ]}
    />
  );
}

/** Sobe do nó da seleção até o bloco (p/h/li/div) dentro da região. */
function currentBlock(region: HTMLElement | null): HTMLElement | null {
  if (!region) return null;
  const selection = window.getSelection();
  let node: Node | null =
    selection && selection.anchorNode ? selection.anchorNode : null;
  if (!node || !region.contains(node)) {
    return (region.firstElementChild as HTMLElement) ?? region;
  }
  let el: HTMLElement | null =
    node.nodeType === Node.ELEMENT_NODE
      ? (node as HTMLElement)
      : node.parentElement;
  while (el && el !== region) {
    if (/^(P|H1|H2|H3|H4|LI|DIV)$/.test(el.tagName) && el.parentElement === region) {
      return el;
    }
    if (el.parentElement === region) return el;
    el = el.parentElement;
  }
  return (region.firstElementChild as HTMLElement) ?? region;
}

/** Estilo compartilhado do conteúdo dos espelhos de cabeçalho/rodapé. */
const mirrorSx: SxProps<Theme> = {
  pointerEvents: 'none',
  '& p': { m: 0 },
};

/** Nos espelhos (páginas 2+), os tokens de campo viram números reais (preview). */
function withPagePreview(
  html: string,
  pageNumber: number,
  totalPages: number
): string {
  return html
    .split(PAGE_NUMBER_TOKEN)
    .join(String(pageNumber))
    .split(TOTAL_PAGES_TOKEN)
    .join(String(totalPages));
}

type RegionKey = 'header' | 'body' | 'footer';

type ResizeCorner = 'nw' | 'ne' | 'sw' | 'se';

interface FrameRect {
  top: number;
  left: number;
  width: number;
  height: number;
}

const RESIZE_CORNERS: ResizeCorner[] = ['nw', 'ne', 'sw', 'se'];

/** O editor sempre renderiza em tema claro, independente do tema do app host. */
const docxEditorLightTheme = createTheme({ palette: { mode: 'light' } });

const DocxEditor = forwardRef<DocxEditorHandle, DocxEditorProps>(
  function DocxEditor(props, ref) {
    const {
      documentBuffer,
      document: documentModel,
      mode,
      showToolbar = false,
      showRuler = false,
      showZoomControl = false,
    } = props;

    const editable = mode === 'editing';

    const [model, setModel] = useState<DocumentModel>(
      () => documentModel ?? { body: '' }
    );
    const [docVersion, setDocVersion] = useState(0);
    const [zoom, setZoom] = useState(1);
    const [margins, setMargins] = useState<PageMarginsTwips>(DEFAULT_MARGINS);
    const [indent, setIndent] = useState<ParagraphIndentTwips>(EMPTY_INDENT);
    const [pageCount, setPageCount] = useState(1);

    // Tamanho de fonte atualmente selecionado na toolbar (estado local do
    // próprio `Toolbar`, espelhado aqui via `onFontSize`) -- usado como
    // default ao normalizar texto sem estilo explícito. Ref, não state: só é
    // lido no momento da normalização, nunca precisa disparar um re-render.
    const currentFontSizeRef = useRef(11);
    const textStyleDefaults = (): ExplicitTextStyleDefaults => ({
      color: '#000000',
      fontSize: `${currentFontSizeRef.current}pt`,
    });

    // HTML espelhado do header/footer nas páginas 2+ (somente visual). Nunca
    // vira uma região contentEditable de verdade (dangerouslySetInnerHTML),
    // então precisa da normalização de estilo explícito aplicada à parte.
    const [mirror, setMirror] = useState(() => ({
      header: ensureExplicitTextStyleInHtml(
        documentModel?.header ?? '',
        textStyleDefaults()
      ),
      footer: ensureExplicitTextStyleInHtml(
        documentModel?.footer ?? '',
        textStyleDefaults()
      ),
    }));
    // Altura medida das regiões reais de header/footer (px, sem zoom).
    const [chromeHeights, setChromeHeights] = useState({ header: 0, footer: 0 });
    // Região com foco de edição (para etiqueta + esmaecimento estilo Word).
    const [focusedRegion, setFocusedRegion] = useState<RegionKey | null>(null);
    // Imagem selecionada para redimensionamento + retângulo da moldura.
    const [selectedImg, setSelectedImg] = useState<HTMLImageElement | null>(null);
    const [frame, setFrame] = useState<FrameRect | null>(null);

    const regionEls = useRef<RegionElements>({});
    const activeRegion = useRef<HTMLDivElement | null>(null);
    const imageInputRef = useRef<HTMLInputElement>(null);
    const rafId = useRef<number | null>(null);
    const pagesColumnRef = useRef<HTMLDivElement>(null);

    const padTop = twipsToPx(margins.top);
    const padRight = twipsToPx(margins.right);
    const padBottom = twipsToPx(margins.bottom);
    const padLeft = twipsToPx(margins.left);

    // Área do corpo em cada página: começa abaixo do header e termina acima
    // do footer (cada um ocupa a área de margem, como no Word).
    const bodyTopPx = Math.max(
      padTop,
      HEADER_FOOTER_DISTANCE_PX + chromeHeights.header
    );
    const bodyBottomPx = Math.max(
      padBottom,
      HEADER_FOOTER_DISTANCE_PX + chromeHeights.footer
    );

    /**
     * Mede os blocos do corpo, calcula as quebras e injeta os espaçadores
     * não-editáveis. Recalculado a cada edição — auto-corrigível.
     */
    const recomputePagination = useCallback(() => {
      const body = regionEls.current.body;
      if (!body) return;

      const headerH = regionEls.current.header?.offsetHeight ?? 0;
      const footerH = regionEls.current.footer?.offsetHeight ?? 0;
      setChromeHeights((prev) =>
        prev.header === headerH && prev.footer === footerH
          ? prev
          : { header: headerH, footer: footerH }
      );

      const top = Math.max(
        twipsToPx(margins.top),
        HEADER_FOOTER_DISTANCE_PX + headerH
      );
      const bottom = Math.max(
        twipsToPx(margins.bottom),
        HEADER_FOOTER_DISTANCE_PX + footerH
      );
      const usableHeightPx = Math.max(PAGE_HEIGHT_PX - top - bottom, 1);
      const interPageGapPx = bottom + PAGE_GAP_PX + top;

      // Mede em coordenadas sem espaçadores (contrato de BlockBox.top).
      let spacerAccum = 0;
      const blocks: BlockBox[] = [];
      const blockEls: HTMLElement[] = [];
      Array.from(body.children).forEach((child) => {
        const el = child as HTMLElement;
        if (el.hasAttribute(PAGE_SPACER_ATTR)) {
          spacerAccum += el.offsetHeight;
          return;
        }
        blocks.push({ top: el.offsetTop - spacerAccum, height: el.offsetHeight });
        blockEls.push(el);
      });

      const layout = computePageLayout(blocks, { usableHeightPx, interPageGapPx });

      body
        .querySelectorAll(`[${PAGE_SPACER_ATTR}]`)
        .forEach((node) => node.remove());
      for (const spacer of layout.spacers) {
        const target = blockEls[spacer.beforeBlockIndex];
        if (target) body.insertBefore(createSpacerElement(spacer.heightPx), target);
      }

      setPageCount(layout.pageCount);
    }, [margins]);

    const schedulePagination = useCallback(() => {
      if (rafId.current !== null) cancelAnimationFrame(rafId.current);
      rafId.current = requestAnimationFrame(() => {
        rafId.current = null;
        recomputePagination();
      });
    }, [recomputePagination]);

    /**
     * Sincroniza os espelhos das páginas 2+ e reflui a paginação.
     * `changedRegion`, quando informado, restringe a normalização de cor à
     * região que realmente mudou (evita percorrer as três a cada tecla);
     * chamadores que não sabem qual região mudou (ex.: toolbar com foco
     * indireto) deixam de fora e as três são normalizadas por segurança.
     */
    const handleContentChanged = useCallback(
      (changedRegion?: HTMLElement | null) => {
        const defaults = textStyleDefaults();
        if (changedRegion) {
          ensureExplicitTextStyle(changedRegion, defaults);
        } else {
          const els = regionEls.current;
          if (els.header) ensureExplicitTextStyle(els.header, defaults);
          if (els.body) ensureExplicitTextStyle(els.body, defaults);
          if (els.footer) ensureExplicitTextStyle(els.footer, defaults);
        }

        const header = regionEls.current.header?.innerHTML ?? '';
        const footer = regionEls.current.footer?.innerHTML ?? '';
        setMirror((prev) =>
          prev.header === header && prev.footer === footer
            ? prev
            : { header, footer }
        );
        schedulePagination();
      },
      [schedulePagination]
    );

    // Importa um .docx quando `documentBuffer` muda.
    useEffect(() => {
      if (!documentBuffer) return;
      let cancelled = false;
      bufferToModel(documentBuffer)
        .then((imported) => {
          if (cancelled) return;
          setModel((prev) => ({ ...imported, variables: prev.variables }));
          setMirror({
            header: ensureExplicitTextStyleInHtml(
              imported.header ?? '',
              textStyleDefaults()
            ),
            footer: ensureExplicitTextStyleInHtml(
              imported.footer ?? '',
              textStyleDefaults()
            ),
          });
          setDocVersion((v) => v + 1);
        });
      return () => {
        cancelled = true;
      };
    }, [documentBuffer]);

    // Repagina após montagem, importação, mudança de margens ou de
    // altura do header/footer (mirror muda a cada edição dessas regiões).
    useEffect(() => {
      recomputePagination();
    }, [recomputePagination, docVersion, mirror]);

    // Imagens carregam de forma assíncrona e mudam a altura dos blocos.
    useEffect(() => {
      const body = regionEls.current.body;
      if (!body) return;
      const onLoad = () => schedulePagination();
      body.addEventListener('load', onLoad, true);
      return () => body.removeEventListener('load', onLoad, true);
    }, [schedulePagination, docVersion]);

    useEffect(
      () => () => {
        if (rafId.current !== null) cancelAnimationFrame(rafId.current);
      },
      []
    );

    const buildModel = useCallback((): DocumentModel => {
      const els = regionEls.current;
      return {
        header: els.header ? els.header.innerHTML : model.header,
        body: els.body ? stripPageSpacers(els.body.innerHTML) : model.body,
        footer: els.footer ? els.footer.innerHTML : model.footer,
        variables: model.variables,
      };
    }, [model]);

    const focusActive = (): HTMLDivElement | null => {
      const el = activeRegion.current ?? regionEls.current.body ?? null;
      el?.focus();
      return el;
    };

    const handleCommand = (command: string, value?: string) => {
      const el = focusActive();
      execFormat(command, value);
      handleContentChanged(el);
    };

    const handleLink = () => {
      const url = window.prompt('URL do link:');
      if (!url) return;
      const el = focusActive();
      execFormat('createLink', url);
      handleContentChanged(el);
    };

    const handleInsertImage = () => imageInputRef.current?.click();

    const onImagePicked = (e: ChangeEvent<HTMLInputElement>) => {
      const file = e.target.files?.[0];
      if (!file) return;
      const reader = new FileReader();
      reader.onload = () => {
        const el = focusActive();
        execFormat('insertImage', String(reader.result));
        handleContentChanged(el);
      };
      reader.readAsDataURL(file);
      e.target.value = '';
    };

    const handleInsertVariable = (name: string) => {
      const el = activeRegion.current ?? regionEls.current.body ?? null;
      if (el) {
        insertTextIntoRegion(el, `{{${name}}}`);
        handleContentChanged(el);
      }
    };

    const handleInsertTable = (rows: number, cols: number) => {
      const el = focusActive();
      if (el) {
        insertTableIntoRegion(el, rows, cols);
        handleContentChanged(el);
      }
    };

    useImperativeHandle(
      ref,
      () => ({
        save: () => modelToDocx(buildModel(), { margins }),
        getModel: () => buildModel(),
        insertVariable: (name: string) => handleInsertVariable(name),
      }),
      [buildModel, margins, handleInsertVariable]
    );

    const handleInsertPageField = (field: 'pageNumber' | 'totalPages') => {
      // Campos de página fazem sentido no rodapé — é o fallback sem foco.
      const el = activeRegion.current ?? regionEls.current.footer ?? null;
      if (el) {
        insertTextIntoRegion(
          el,
          field === 'pageNumber' ? PAGE_NUMBER_TOKEN : TOTAL_PAGES_TOKEN
        );
        handleContentChanged(el);
      }
    };

    const applyIndent = (next: ParagraphIndentTwips) => {
      setIndent(next);
      const block = currentBlock(activeRegion.current ?? regionEls.current.body ?? null);
      if (block) {
        block.style.textIndent = `${twipsToPx(next.firstLine)}px`;
        block.style.marginLeft = `${twipsToPx(next.left)}px`;
        block.style.marginRight = `${twipsToPx(next.right)}px`;
      }
      schedulePagination();
    };

    const registerRegion =
      (key: keyof RegionElements) => (el: HTMLDivElement | null) => {
        regionEls.current[key] = el;
      };

    const onRegionFocus = (el: HTMLDivElement) => {
      activeRegion.current = el;
      const els = regionEls.current;
      setFocusedRegion(
        el === els.header ? 'header' : el === els.footer ? 'footer' : 'body'
      );
    };

    const onRegionBlur = () => setFocusedRegion(null);

    const editingChrome = focusedRegion === 'header' || focusedRegion === 'footer';

    /** Recalcula a moldura de resize sobre a imagem selecionada (px sem zoom). */
    const updateFrame = useCallback(() => {
      const img = selectedImg;
      const column = pagesColumnRef.current;
      if (!img || !img.isConnected || !column) {
        setFrame(null);
        return;
      }
      const imgRect = img.getBoundingClientRect();
      const colRect = column.getBoundingClientRect();
      setFrame({
        top: (imgRect.top - colRect.top) / zoom,
        left: (imgRect.left - colRect.left) / zoom,
        width: imgRect.width / zoom,
        height: imgRect.height / zoom,
      });
    }, [selectedImg, zoom]);

    const updateFrameRef = useRef(updateFrame);
    useEffect(() => {
      updateFrameRef.current = updateFrame;
    });

    // Reposiciona a moldura quando o layout muda; deseleciona ao reimportar.
    useEffect(() => {
      updateFrame();
    }, [updateFrame, pageCount, margins, mirror]);
    useEffect(() => {
      setSelectedImg(null);
    }, [docVersion]);

    /** Seleção de imagem por delegação de clique na coluna de páginas. */
    const handleColumnClick = (e: ReactMouseEvent<HTMLDivElement>) => {
      if (!editable) return;
      const target = e.target as HTMLElement;
      if (
        target instanceof HTMLImageElement &&
        target.closest('[contenteditable]')
      ) {
        setSelectedImg(target);
      } else {
        setSelectedImg(null);
      }
    };

    const startResize = (corner: ResizeCorner) => (e: ReactMouseEvent) => {
      const img = selectedImg;
      if (!img) return;
      e.preventDefault();
      e.stopPropagation();
      const startX = e.clientX;
      const startWidth = img.offsetWidth;
      const region = img.closest('[contenteditable]') as HTMLElement | null;
      const maxWidth = region ? region.clientWidth : PAGE_WIDTH_PX;
      const sign = corner === 'ne' || corner === 'se' ? 1 : -1;

      const onMove = (ev: globalThis.MouseEvent) => {
        const dx = ((ev.clientX - startX) / zoom) * sign;
        const next = Math.round(Math.min(maxWidth, Math.max(20, startWidth + dx)));
        img.style.width = `${next}px`;
        img.style.height = 'auto';
        updateFrameRef.current();
      };
      const onUp = () => {
        document.removeEventListener('mousemove', onMove);
        document.removeEventListener('mouseup', onUp);
        // Fixa a altura em px: a exportação lê style width/height (px → EMU).
        img.style.height = `${img.offsetHeight}px`;
        handleContentChanged(region);
        updateFrameRef.current();
      };
      document.addEventListener('mousemove', onMove);
      document.addEventListener('mouseup', onUp);
    };

    const columnHeight =
      pageCount * PAGE_HEIGHT_PX + (pageCount - 1) * PAGE_GAP_PX;
    const usableFirstPagePx = Math.max(
      PAGE_HEIGHT_PX - bodyTopPx - bodyBottomPx,
      24
    );

    return (
      <ThemeProvider theme={docxEditorLightTheme}>
      <Box
        sx={{
          display: 'flex',
          flexDirection: 'column',
          height: '100%',
          bgcolor: 'grey.200',
        }}
      >
        {showToolbar && (
          <Box
            sx={{
              display: 'flex',
              alignItems: 'center',
              gap: 1,
              flexWrap: 'wrap',
              position: 'sticky',
              top: 0,
              zIndex: 4,
            }}
          >
            <Box sx={{ flex: 1, minWidth: 0 }}>
              <Toolbar
                variables={model.variables ?? []}
                onCommand={handleCommand}
                onFontFamily={(f) => {
                  const el = focusActive();
                  applyFontFamily(f);
                  handleContentChanged(el);
                }}
                onFontSize={(pt) => {
                  currentFontSizeRef.current = pt;
                  const el = focusActive();
                  if (el) applyFontSize(el, pt);
                  handleContentChanged(el);
                }}
                onFormatBlock={(tag) => handleCommand('formatBlock', tag)}
                onColor={(c) => handleCommand('foreColor', c)}
                onHighlight={(c) => handleCommand('hiliteColor', c)}
                onLink={handleLink}
                onInsertImage={handleInsertImage}
                onInsertTable={handleInsertTable}
                onInsertVariable={handleInsertVariable}
                onInsertPageField={handleInsertPageField}
              />
            </Box>
            {showZoomControl && (
              <Box sx={{ px: 1 }}>
                <ZoomControl zoom={zoom} onChange={setZoom} />
              </Box>
            )}
          </Box>
        )}

        <input
          ref={imageInputRef}
          type="file"
          accept="image/*"
          style={{ display: 'none' }}
          onChange={onImagePicked}
        />

        <Box sx={{ flex: 1, overflow: 'auto', py: 3 }}>
          {showRuler && (
            <Box sx={{ display: 'flex', justifyContent: 'center', mb: 1 }}>
              <Ruler
                pageWidthPx={PAGE_WIDTH_PX}
                zoom={zoom}
                margins={margins}
                indent={indent}
                onMarginsChange={setMargins}
                onIndentChange={applyIndent}
              />
            </Box>
          )}

          <Box
            ref={pagesColumnRef}
            onClick={handleColumnClick}
            sx={{
              width: PAGE_WIDTH_PX,
              height: columnHeight,
              transform: `scale(${zoom})`,
              transformOrigin: 'top center',
              mx: 'auto',
              position: 'relative',
            }}
          >
            {/* Camada 0: o "papel" de cada página + espelhos de header/footer. */}
            {Array.from({ length: pageCount }, (_, page) => (
              <Box
                key={page}
                data-page-index={page}
                sx={{
                  position: 'absolute',
                  top: page * (PAGE_HEIGHT_PX + PAGE_GAP_PX),
                  left: 0,
                  width: '100%',
                  height: PAGE_HEIGHT_PX,
                  bgcolor: 'background.paper',
                  boxShadow: 3,
                  zIndex: 0,
                }}
              >
                {page > 0 && (
                  <>
                    <Box
                      aria-hidden
                      sx={{
                        ...mirrorSx,
                        position: 'absolute',
                        top: HEADER_FOOTER_DISTANCE_PX,
                        left: padLeft,
                        right: padRight,
                        zIndex: 2,
                        opacity: focusedRegion === 'body' ? 0.55 : 1,
                        transition: 'opacity 120ms',
                      }}
                      dangerouslySetInnerHTML={{
                        __html: withPagePreview(mirror.header, page + 1, pageCount),
                      }}
                    />
                    <Box
                      aria-hidden
                      sx={{
                        ...mirrorSx,
                        position: 'absolute',
                        bottom: HEADER_FOOTER_DISTANCE_PX,
                        left: padLeft,
                        right: padRight,
                        zIndex: 2,
                        opacity: focusedRegion === 'body' ? 0.55 : 1,
                        transition: 'opacity 120ms',
                      }}
                      dangerouslySetInnerHTML={{
                        __html: withPagePreview(mirror.footer, page + 1, pageCount),
                      }}
                    />
                  </>
                )}
              </Box>
            ))}

            {/* Camada 2: header/footer reais (editáveis), fixos na página 1.
                Ficam fora do map para não perderem o DOM quando pageCount muda. */}
            <Box
              sx={{
                position: 'absolute',
                top: 0,
                left: 0,
                width: '100%',
                height: PAGE_HEIGHT_PX,
                zIndex: 2,
                pointerEvents: 'none',
              }}
            >
              <Box
                sx={{
                  position: 'absolute',
                  top: HEADER_FOOTER_DISTANCE_PX,
                  left: padLeft,
                  right: padRight,
                  pointerEvents: 'auto',
                  opacity: focusedRegion === 'body' ? 0.55 : 1,
                  transition: 'opacity 120ms',
                  ...(focusedRegion === 'header' && {
                    outline: '1px dashed',
                    outlineColor: 'primary.main',
                    outlineOffset: '4px',
                  }),
                }}
              >
                {focusedRegion === 'header' && (
                  <Chip
                    label="Cabeçalho"
                    size="small"
                    color="primary"
                    sx={{
                      position: 'absolute',
                      top: -32,
                      left: -4,
                      borderRadius: 0.5,
                      pointerEvents: 'none',
                    }}
                  />
                )}
                <EditableRegion
                  key={`header-${docVersion}`}
                  html={model.header ?? ''}
                  editable={editable}
                  ariaLabel="Cabeçalho"
                  placeholder="Cabeçalho (opcional)"
                  styleDefaults={textStyleDefaults()}
                  onRegister={registerRegion('header')}
                  onFocus={onRegionFocus}
                  onBlur={onRegionBlur}
                  onInput={() => handleContentChanged(regionEls.current.header)}
                />
              </Box>
              <Box
                sx={{
                  position: 'absolute',
                  bottom: HEADER_FOOTER_DISTANCE_PX,
                  left: padLeft,
                  right: padRight,
                  pointerEvents: 'auto',
                  opacity: focusedRegion === 'body' ? 0.55 : 1,
                  transition: 'opacity 120ms',
                  ...(focusedRegion === 'footer' && {
                    outline: '1px dashed',
                    outlineColor: 'primary.main',
                    outlineOffset: '4px',
                  }),
                }}
              >
                {focusedRegion === 'footer' && (
                  <Chip
                    label="Rodapé"
                    size="small"
                    color="primary"
                    sx={{
                      position: 'absolute',
                      bottom: -32,
                      left: -4,
                      borderRadius: 0.5,
                      pointerEvents: 'none',
                    }}
                  />
                )}
                <EditableRegion
                  key={`footer-${docVersion}`}
                  html={model.footer ?? ''}
                  editable={editable}
                  ariaLabel="Rodapé"
                  placeholder="Rodapé (opcional)"
                  styleDefaults={textStyleDefaults()}
                  onRegister={registerRegion('footer')}
                  onFocus={onRegionFocus}
                  onBlur={onRegionBlur}
                  onInput={() => handleContentChanged(regionEls.current.footer)}
                />
              </Box>
            </Box>

            {/* Camada 1: corpo contínuo atravessando as páginas; os espaçadores
                fazem os blocos pularem as zonas de rodapé/cabeçalho. */}
            <Box
              sx={{
                position: 'absolute',
                top: bodyTopPx,
                left: padLeft,
                width: PAGE_WIDTH_PX - padLeft - padRight,
                zIndex: 1,
                opacity: editingChrome ? 0.45 : 1,
                transition: 'opacity 120ms',
              }}
            >
              <EditableRegion
                key={`body-${docVersion}`}
                html={model.body}
                editable={editable}
                ariaLabel="Corpo do documento"
                placeholder="Digite o conteúdo do template…"
                sx={{ minHeight: usableFirstPagePx }}
                styleDefaults={textStyleDefaults()}
                onRegister={registerRegion('body')}
                onFocus={onRegionFocus}
                onBlur={onRegionBlur}
                onInput={() => handleContentChanged(regionEls.current.body)}
              />
            </Box>

            {/* Moldura de redimensionamento da imagem selecionada. */}
            {editable && selectedImg && frame && (
              <Box
                data-testid="image-resize-frame"
                sx={{
                  position: 'absolute',
                  top: frame.top,
                  left: frame.left,
                  width: frame.width,
                  height: frame.height,
                  border: '1px solid',
                  borderColor: 'primary.main',
                  zIndex: 3,
                  pointerEvents: 'none',
                }}
              >
                {RESIZE_CORNERS.map((corner) => (
                  <Box
                    key={corner}
                    data-testid="image-resize-handle"
                    onMouseDown={startResize(corner)}
                    sx={{
                      position: 'absolute',
                      width: 10,
                      height: 10,
                      bgcolor: 'primary.main',
                      border: '1px solid #fff',
                      pointerEvents: 'auto',
                      cursor:
                        corner === 'nw' || corner === 'se'
                          ? 'nwse-resize'
                          : 'nesw-resize',
                      top: corner.startsWith('n') ? -5 : 'auto',
                      bottom: corner.startsWith('s') ? -5 : 'auto',
                      left: corner.endsWith('w') ? -5 : 'auto',
                      right: corner.endsWith('e') ? -5 : 'auto',
                    }}
                  />
                ))}
              </Box>
            )}

          </Box>
        </Box>
      </Box>
      </ThemeProvider>
    );
  }
);

export default DocxEditor;
