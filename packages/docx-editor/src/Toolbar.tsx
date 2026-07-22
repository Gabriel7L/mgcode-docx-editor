import { useRef, useState } from 'react';
import {
  Box,
  Divider,
  IconButton,
  Menu,
  MenuItem,
  Popover,
  Select,
  Tooltip,
  Button,
  Typography,
} from '@mui/material';
import UndoIcon from '@mui/icons-material/Undo';
import RedoIcon from '@mui/icons-material/Redo';
import FormatBoldIcon from '@mui/icons-material/FormatBold';
import FormatItalicIcon from '@mui/icons-material/FormatItalic';
import FormatUnderlinedIcon from '@mui/icons-material/FormatUnderlined';
import StrikethroughSIcon from '@mui/icons-material/StrikethroughS';
import FormatColorTextIcon from '@mui/icons-material/FormatColorText';
import BorderColorIcon from '@mui/icons-material/BorderColor';
import LinkIcon from '@mui/icons-material/Link';
import SuperscriptIcon from '@mui/icons-material/Superscript';
import SubscriptIcon from '@mui/icons-material/Subscript';
import FormatAlignLeftIcon from '@mui/icons-material/FormatAlignLeft';
import FormatAlignCenterIcon from '@mui/icons-material/FormatAlignCenter';
import FormatAlignRightIcon from '@mui/icons-material/FormatAlignRight';
import FormatAlignJustifyIcon from '@mui/icons-material/FormatAlignJustify';
import FormatListBulletedIcon from '@mui/icons-material/FormatListBulleted';
import FormatListNumberedIcon from '@mui/icons-material/FormatListNumbered';
import FormatIndentDecreaseIcon from '@mui/icons-material/FormatIndentDecrease';
import FormatIndentIncreaseIcon from '@mui/icons-material/FormatIndentIncrease';
import FormatClearIcon from '@mui/icons-material/FormatClear';
import ImageIcon from '@mui/icons-material/Image';
import TableChartIcon from '@mui/icons-material/TableChart';
import DataObjectIcon from '@mui/icons-material/DataObject';
import AddIcon from '@mui/icons-material/Add';
import RemoveIcon from '@mui/icons-material/Remove';

const FONT_FAMILIES = [
  'Arial',
  'Times New Roman',
  'Calibri',
  'Courier New',
  'Georgia',
  'Verdana',
];

const BLOCK_FORMATS: Array<{ label: string; tag: string }> = [
  { label: 'Texto normal', tag: 'P' },
  { label: 'Título 1', tag: 'H1' },
  { label: 'Título 2', tag: 'H2' },
  { label: 'Título 3', tag: 'H3' },
];

/** Tamanho máximo do grid de seleção de tabela (igual ao padrão do Word). */
const TABLE_GRID_ROWS = 8;
const TABLE_GRID_COLS = 10;
const TABLE_GRID_CELL_PX = 20;

export interface ToolbarProps {
  onCommand: (command: string, value?: string) => void;
  onFontFamily: (family: string) => void;
  onFontSize: (pt: number) => void;
  onFormatBlock: (tag: string) => void;
  onColor: (color: string) => void;
  onHighlight: (color: string) => void;
  onLink: () => void;
  onInsertImage: () => void;
  onInsertTable: (rows: number, cols: number) => void;
  onInsertVariable: (name: string) => void;
  onInsertPageField: (field: 'pageNumber' | 'totalPages') => void;
  variables: string[];
}

function Toolbar(props: ToolbarProps) {
  const [fontFamily, setFontFamilyState] = useState('Arial');
  const [fontSize, setFontSizeState] = useState(11);
  const [blockTag, setBlockTag] = useState('P');

  const [varAnchor, setVarAnchor] = useState<null | HTMLElement>(null);
  const colorInputRef = useRef<HTMLInputElement>(null);
  const highlightInputRef = useRef<HTMLInputElement>(null);

  const [tableAnchor, setTableAnchor] = useState<null | HTMLElement>(null);
  const [tableHover, setTableHover] = useState({ row: 0, col: 0 });

  const closeTablePicker = () => {
    setTableAnchor(null);
    setTableHover({ row: 0, col: 0 });
  };

  const changeFontSize = (next: number) => {
    const clamped = Math.min(96, Math.max(1, next));
    setFontSizeState(clamped);
    props.onFontSize(clamped);
  };

  return (
    <Box
      sx={{
        display: 'flex',
        alignItems: 'center',
        flexWrap: 'wrap',
        gap: 0.5,
        px: 1,
        py: 0.5,
        borderBottom: 1,
        borderColor: 'divider',
        bgcolor: 'background.paper',
      }}
      // Impede que clicar na toolbar tire o foco (e a seleção) da região.
      onMouseDown={(e) => e.preventDefault()}
    >
      <Tooltip title="Desfazer">
        <IconButton size="small" onClick={() => props.onCommand('undo')}>
          <UndoIcon fontSize="small" />
        </IconButton>
      </Tooltip>
      <Tooltip title="Refazer">
        <IconButton size="small" onClick={() => props.onCommand('redo')}>
          <RedoIcon fontSize="small" />
        </IconButton>
      </Tooltip>

      <Divider orientation="vertical" flexItem sx={{ mx: 0.5 }} />

      <Select
        size="small"
        value={blockTag}
        onChange={(e) => {
          setBlockTag(e.target.value);
          props.onFormatBlock(e.target.value);
        }}
        sx={{ minWidth: 130, height: 32 }}
      >
        {BLOCK_FORMATS.map((b) => (
          <MenuItem key={b.tag} value={b.tag}>
            {b.label}
          </MenuItem>
        ))}
      </Select>

      <Select
        size="small"
        value={fontFamily}
        onChange={(e) => {
          setFontFamilyState(e.target.value);
          props.onFontFamily(e.target.value);
        }}
        sx={{ minWidth: 130, height: 32 }}
      >
        {FONT_FAMILIES.map((f) => (
          <MenuItem key={f} value={f} style={{ fontFamily: f }}>
            {f}
          </MenuItem>
        ))}
      </Select>

      <Box sx={{ display: 'flex', alignItems: 'center' }}>
        <Tooltip title="Diminuir fonte">
          <IconButton
            size="small"
            aria-label="Diminuir fonte"
            onClick={() => changeFontSize(fontSize - 1)}
          >
            <RemoveIcon fontSize="small" />
          </IconButton>
        </Tooltip>
        <Typography
          component="span"
          sx={{
            minWidth: 24,
            textAlign: 'center',
            fontVariantNumeric: 'tabular-nums',
            // Fixo (nao 'text.primary'): o app anfitriao pode injetar um tema
            // escuro cujo texto padrao vira branco, tornando o numero
            // invisivel sobre o fundo claro da toolbar (ver DocxEditor.tsx).
            color: '#000000',
          }}
        >
          {fontSize}
        </Typography>
        <Tooltip title="Aumentar fonte">
          <IconButton
            size="small"
            aria-label="Aumentar fonte"
            onClick={() => changeFontSize(fontSize + 1)}
          >
            <AddIcon fontSize="small" />
          </IconButton>
        </Tooltip>
      </Box>

      <Divider orientation="vertical" flexItem sx={{ mx: 0.5 }} />

      <Tooltip title="Negrito">
        <IconButton size="small" onClick={() => props.onCommand('bold')}>
          <FormatBoldIcon fontSize="small" />
        </IconButton>
      </Tooltip>
      <Tooltip title="Itálico">
        <IconButton size="small" onClick={() => props.onCommand('italic')}>
          <FormatItalicIcon fontSize="small" />
        </IconButton>
      </Tooltip>
      <Tooltip title="Sublinhado">
        <IconButton size="small" onClick={() => props.onCommand('underline')}>
          <FormatUnderlinedIcon fontSize="small" />
        </IconButton>
      </Tooltip>
      <Tooltip title="Tachado">
        <IconButton
          size="small"
          onClick={() => props.onCommand('strikeThrough')}
        >
          <StrikethroughSIcon fontSize="small" />
        </IconButton>
      </Tooltip>

      <Tooltip title="Cor do texto">
        <IconButton size="small" onClick={() => colorInputRef.current?.click()}>
          <FormatColorTextIcon fontSize="small" />
        </IconButton>
      </Tooltip>
      <input
        ref={colorInputRef}
        type="color"
        aria-label="Cor do texto"
        style={{ display: 'none' }}
        onChange={(e) => props.onColor(e.target.value)}
      />
      <Tooltip title="Realce">
        <IconButton
          size="small"
          onClick={() => highlightInputRef.current?.click()}
        >
          <BorderColorIcon fontSize="small" />
        </IconButton>
      </Tooltip>
      <input
        ref={highlightInputRef}
        type="color"
        aria-label="Cor de realce"
        style={{ display: 'none' }}
        onChange={(e) => props.onHighlight(e.target.value)}
      />

      <Tooltip title="Inserir link">
        <IconButton size="small" onClick={props.onLink}>
          <LinkIcon fontSize="small" />
        </IconButton>
      </Tooltip>
      <Tooltip title="Sobrescrito">
        <IconButton size="small" onClick={() => props.onCommand('superscript')}>
          <SuperscriptIcon fontSize="small" />
        </IconButton>
      </Tooltip>
      <Tooltip title="Subscrito">
        <IconButton size="small" onClick={() => props.onCommand('subscript')}>
          <SubscriptIcon fontSize="small" />
        </IconButton>
      </Tooltip>

      <Divider orientation="vertical" flexItem sx={{ mx: 0.5 }} />

      <Tooltip title="Alinhar à esquerda">
        <IconButton size="small" onClick={() => props.onCommand('justifyLeft')}>
          <FormatAlignLeftIcon fontSize="small" />
        </IconButton>
      </Tooltip>
      <Tooltip title="Centralizar">
        <IconButton
          size="small"
          onClick={() => props.onCommand('justifyCenter')}
        >
          <FormatAlignCenterIcon fontSize="small" />
        </IconButton>
      </Tooltip>
      <Tooltip title="Alinhar à direita">
        <IconButton
          size="small"
          onClick={() => props.onCommand('justifyRight')}
        >
          <FormatAlignRightIcon fontSize="small" />
        </IconButton>
      </Tooltip>
      <Tooltip title="Justificar">
        <IconButton size="small" onClick={() => props.onCommand('justifyFull')}>
          <FormatAlignJustifyIcon fontSize="small" />
        </IconButton>
      </Tooltip>

      <Tooltip title="Lista com marcadores">
        <IconButton
          size="small"
          onClick={() => props.onCommand('insertUnorderedList')}
        >
          <FormatListBulletedIcon fontSize="small" />
        </IconButton>
      </Tooltip>
      <Tooltip title="Lista numerada">
        <IconButton
          size="small"
          onClick={() => props.onCommand('insertOrderedList')}
        >
          <FormatListNumberedIcon fontSize="small" />
        </IconButton>
      </Tooltip>
      <Tooltip title="Diminuir recuo">
        <IconButton size="small" onClick={() => props.onCommand('outdent')}>
          <FormatIndentDecreaseIcon fontSize="small" />
        </IconButton>
      </Tooltip>
      <Tooltip title="Aumentar recuo">
        <IconButton size="small" onClick={() => props.onCommand('indent')}>
          <FormatIndentIncreaseIcon fontSize="small" />
        </IconButton>
      </Tooltip>

      <Divider orientation="vertical" flexItem sx={{ mx: 0.5 }} />

      <Tooltip title="Inserir imagem">
        <IconButton size="small" onClick={props.onInsertImage}>
          <ImageIcon fontSize="small" />
        </IconButton>
      </Tooltip>
      <Tooltip title="Inserir tabela">
        <IconButton
          size="small"
          aria-label="Inserir tabela"
          onClick={(e) => setTableAnchor(e.currentTarget)}
        >
          <TableChartIcon fontSize="small" />
        </IconButton>
      </Tooltip>
      <Popover
        open={Boolean(tableAnchor)}
        anchorEl={tableAnchor}
        onClose={closeTablePicker}
      >
        <Box sx={{ p: 1 }} onMouseLeave={() => setTableHover({ row: 0, col: 0 })}>
          <Box
            sx={{
              display: 'grid',
              gridTemplateColumns: `repeat(${TABLE_GRID_COLS}, ${TABLE_GRID_CELL_PX}px)`,
              gap: '2px',
            }}
          >
            {Array.from({ length: TABLE_GRID_ROWS }).map((_, row) =>
              Array.from({ length: TABLE_GRID_COLS }).map((_, col) => (
                <Box
                  key={`${row}-${col}`}
                  component="button"
                  type="button"
                  aria-label={`Tabela ${row + 1} x ${col + 1}`}
                  onMouseEnter={() => setTableHover({ row, col })}
                  onClick={() => {
                    // Usa o row/col da PROPRIA celula clicada, nao o estado
                    // de hover -- um clique programatico (ou rapido demais
                    // pro React processar o mouseenter antes) pode disparar
                    // sem um evento de hover previo, deixando `tableHover`
                    // parado no valor default (0, 0).
                    props.onInsertTable(row + 1, col + 1);
                    closeTablePicker();
                  }}
                  sx={{
                    width: TABLE_GRID_CELL_PX,
                    height: TABLE_GRID_CELL_PX,
                    p: 0,
                    border: 1,
                    borderColor: 'divider',
                    cursor: 'pointer',
                    bgcolor:
                      row <= tableHover.row && col <= tableHover.col
                        ? 'primary.light'
                        : 'transparent',
                  }}
                />
              ))
            )}
          </Box>
          <Typography variant="caption" sx={{ display: 'block', mt: 0.5 }}>
            {tableHover.row + 1} x {tableHover.col + 1}
          </Typography>
        </Box>
      </Popover>
      <Tooltip title="Limpar formatação">
        <IconButton
          size="small"
          onClick={() => props.onCommand('removeFormat')}
        >
          <FormatClearIcon fontSize="small" />
        </IconButton>
      </Tooltip>

      <Button
        size="small"
        variant="outlined"
        startIcon={<DataObjectIcon />}
        onClick={(e) => setVarAnchor(e.currentTarget)}
        sx={{ ml: 0.5, textTransform: 'none' }}
      >
        Variável
      </Button>
      <Menu
        anchorEl={varAnchor}
        open={Boolean(varAnchor)}
        onClose={() => setVarAnchor(null)}
      >
        {props.variables.map((name) => (
          <MenuItem
            key={name}
            onClick={() => {
              props.onInsertVariable(name);
              setVarAnchor(null);
            }}
          >
            {name}
          </MenuItem>
        ))}
        {props.variables.length > 0 && <Divider />}
        <MenuItem
          onClick={() => {
            props.onInsertPageField('pageNumber');
            setVarAnchor(null);
          }}
        >
          Nº da página
        </MenuItem>
        <MenuItem
          onClick={() => {
            props.onInsertPageField('totalPages');
            setVarAnchor(null);
          }}
        >
          Total de páginas
        </MenuItem>
      </Menu>
    </Box>
  );
}

export default Toolbar;
