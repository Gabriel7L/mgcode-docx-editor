import { useCallback, useRef } from 'react';
import { Box } from '@mui/material';
import { PageMarginsTwips } from './types';
import { pxToTwips, twipsToPx, PX_PER_INCH } from './docx/units';

export interface ParagraphIndentTwips {
  firstLine: number;
  left: number;
  right: number;
}

export interface RulerProps {
  /** Largura total da página em px a 100% de zoom. */
  pageWidthPx: number;
  zoom: number;
  margins: PageMarginsTwips;
  indent: ParagraphIndentTwips;
  onMarginsChange: (margins: PageMarginsTwips) => void;
  onIndentChange: (indent: ParagraphIndentTwips) => void;
}

const RULER_HEIGHT = 24;

type DragKind =
  | 'leftMargin'
  | 'rightMargin'
  | 'firstLineIndent'
  | 'leftIndent'
  | 'rightIndent';

function Ruler(props: RulerProps) {
  const { pageWidthPx, zoom, margins, indent } = props;
  const barRef = useRef<HTMLDivElement>(null);
  const scaledWidth = pageWidthPx * zoom;

  // px (na tela) -> twips (independente do zoom)
  const screenPxToTwips = useCallback(
    (px: number) => pxToTwips(px / zoom),
    [zoom]
  );

  const leftMarginPx = twipsToPx(margins.left) * zoom;
  const rightMarginFromLeftPx =
    (pageWidthPx - twipsToPx(margins.right)) * zoom;
  const firstLinePx =
    (twipsToPx(margins.left) + twipsToPx(indent.firstLine)) * zoom;
  const leftIndentPx =
    (twipsToPx(margins.left) + twipsToPx(indent.left)) * zoom;
  const rightIndentPx =
    (pageWidthPx - twipsToPx(margins.right) - twipsToPx(indent.right)) * zoom;

  const startDrag = (kind: DragKind) => (e: React.MouseEvent) => {
    e.preventDefault();
    const bar = barRef.current;
    if (!bar) return;

    const onMove = (ev: MouseEvent) => {
      const rect = bar.getBoundingClientRect();
      const x = Math.min(Math.max(ev.clientX - rect.left, 0), scaledWidth);
      const twipsFromLeft = screenPxToTwips(x);
      const pageWidthTwips = pxToTwips(pageWidthPx);

      switch (kind) {
        case 'leftMargin': {
          const left = Math.min(twipsFromLeft, pageWidthTwips - margins.right - 720);
          props.onMarginsChange({ ...margins, left: Math.max(0, left) });
          break;
        }
        case 'rightMargin': {
          const right = Math.min(
            pageWidthTwips - twipsFromLeft,
            pageWidthTwips - margins.left - 720
          );
          props.onMarginsChange({ ...margins, right: Math.max(0, right) });
          break;
        }
        case 'firstLineIndent': {
          props.onIndentChange({
            ...indent,
            firstLine: Math.max(0, twipsFromLeft - margins.left),
          });
          break;
        }
        case 'leftIndent': {
          props.onIndentChange({
            ...indent,
            left: Math.max(0, twipsFromLeft - margins.left),
          });
          break;
        }
        case 'rightIndent': {
          props.onIndentChange({
            ...indent,
            right: Math.max(0, pageWidthTwips - margins.right - twipsFromLeft),
          });
          break;
        }
      }
    };

    const onUp = () => {
      window.removeEventListener('mousemove', onMove);
      window.removeEventListener('mouseup', onUp);
    };
    window.addEventListener('mousemove', onMove);
    window.addEventListener('mouseup', onUp);
  };

  const ticks = [];
  const inches = Math.floor(pageWidthPx / PX_PER_INCH);
  for (let i = 0; i <= inches; i++) {
    ticks.push(
      <Box
        key={i}
        sx={{
          position: 'absolute',
          left: i * PX_PER_INCH * zoom,
          top: 0,
          bottom: 0,
          borderLeft: '1px solid',
          borderColor: 'text.disabled',
          fontSize: 9,
          color: 'text.secondary',
          pl: '2px',
        }}
      >
        {i}
      </Box>
    );
  }

  const marginHandleSx = {
    position: 'absolute' as const,
    top: 0,
    width: 8,
    height: RULER_HEIGHT,
    cursor: 'ew-resize',
    bgcolor: 'primary.main',
    opacity: 0.6,
    transform: 'translateX(-50%)',
    '&:hover': { opacity: 1 },
  };

  const indentHandleSx = {
    position: 'absolute' as const,
    width: 0,
    height: 0,
    cursor: 'ew-resize',
    borderLeft: '6px solid transparent',
    borderRight: '6px solid transparent',
    transform: 'translateX(-50%)',
  };

  return (
    <Box
      ref={barRef}
      sx={{
        position: 'relative',
        height: RULER_HEIGHT,
        width: scaledWidth,
        bgcolor: 'grey.100',
        borderBottom: 1,
        borderColor: 'divider',
        userSelect: 'none',
        mx: 'auto',
      }}
      role="presentation"
      aria-label="Régua"
    >
      {ticks}

      {/* Área fora das margens sombreada */}
      <Box
        sx={{
          position: 'absolute',
          left: 0,
          top: 0,
          bottom: 0,
          width: leftMarginPx,
          bgcolor: 'grey.300',
          opacity: 0.5,
        }}
      />
      <Box
        sx={{
          position: 'absolute',
          left: rightMarginFromLeftPx,
          right: 0,
          top: 0,
          bottom: 0,
          bgcolor: 'grey.300',
          opacity: 0.5,
        }}
      />

      {/* Marcadores de margem de página */}
      <Box
        sx={{ ...marginHandleSx, left: leftMarginPx }}
        onMouseDown={startDrag('leftMargin')}
        aria-label="Margem esquerda"
      />
      <Box
        sx={{ ...marginHandleSx, left: rightMarginFromLeftPx }}
        onMouseDown={startDrag('rightMargin')}
        aria-label="Margem direita"
      />

      {/* Recuo de primeira linha (triângulo apontando para baixo, no topo) */}
      <Box
        sx={{
          ...indentHandleSx,
          left: firstLinePx,
          top: 0,
          borderTop: '7px solid',
          borderTopColor: 'primary.dark',
        }}
        onMouseDown={startDrag('firstLineIndent')}
        aria-label="Recuo da primeira linha"
      />
      {/* Recuo à esquerda (triângulo apontando para cima, na base) */}
      <Box
        sx={{
          ...indentHandleSx,
          left: leftIndentPx,
          bottom: 0,
          borderBottom: '7px solid',
          borderBottomColor: 'primary.dark',
        }}
        onMouseDown={startDrag('leftIndent')}
        aria-label="Recuo à esquerda"
      />
      {/* Recuo à direita (triângulo apontando para cima, na base) */}
      <Box
        sx={{
          ...indentHandleSx,
          left: rightIndentPx,
          bottom: 0,
          borderBottom: '7px solid',
          borderBottomColor: 'primary.dark',
        }}
        onMouseDown={startDrag('rightIndent')}
        aria-label="Recuo à direita"
      />
    </Box>
  );
}

export default Ruler;
