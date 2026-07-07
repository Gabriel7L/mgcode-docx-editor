/**
 * Comandos de edição sobre regiões contentEditable.
 *
 * Usa document.execCommand (depreciado, porém suportado em todos os browsers
 * atuais) por ser o caminho pragmático para um editor "do zero" sem framework
 * de edição. A inserção de variável usa a Range API diretamente para ser
 * determinística (e testável fora de browser real).
 */

/** Executa um comando de formatação, preferindo estilos inline (CSS). */
export function execFormat(command: string, value?: string): void {
  document.execCommand('styleWithCSS', false, 'true');
  document.execCommand(command, false, value);
}

/**
 * Aplica tamanho de fonte em pt à seleção.
 * execCommand('fontSize') só aceita os tamanhos legados 1..7, então usamos o
 * valor 7 como marcador e trocamos os <font size="7"> gerados por spans com
 * font-size real em pt.
 */
export function setFontSize(region: HTMLElement, pt: number): void {
  document.execCommand('styleWithCSS', false, 'false');
  document.execCommand('fontSize', false, '7');
  const marked = region.querySelectorAll('font[size="7"]');
  marked.forEach((el) => {
    el.removeAttribute('size');
    (el as HTMLElement).style.fontSize = `${pt}pt`;
  });
}

/** Aplica família de fonte à seleção. */
export function setFontFamily(family: string): void {
  document.execCommand('styleWithCSS', false, 'true');
  document.execCommand('fontName', false, family);
}

/**
 * Insere texto (ex.: "{{patientName}}") na região.
 * Se houver uma seleção dentro da região, insere no cursor; caso contrário,
 * anexa ao fim da região.
 */
export function insertTextIntoRegion(region: HTMLElement, text: string): void {
  region.focus();
  const selection = window.getSelection();
  const node = document.createTextNode(text);

  if (
    selection &&
    selection.rangeCount > 0 &&
    selection.anchorNode &&
    region.contains(selection.anchorNode)
  ) {
    const range = selection.getRangeAt(0);
    range.deleteContents();
    range.insertNode(node);
    range.setStartAfter(node);
    range.setEndAfter(node);
    selection.removeAllRanges();
    selection.addRange(range);
  } else {
    region.appendChild(node);
  }
}
