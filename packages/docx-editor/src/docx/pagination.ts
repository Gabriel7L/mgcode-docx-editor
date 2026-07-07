/**
 * Cálculo puro de quebras de página por bloco (sem DOM).
 *
 * Coordenadas no espaço do corpo contínuo: a área útil da página N (0-based)
 * ocupa [N*(usable+gap), N*(usable+gap) + usable]. A "zona morta" entre áreas
 * úteis (rodapé + espaço visual entre páginas + cabeçalho) tem altura `gap`.
 */

export interface BlockBox {
  /**
   * Posição do topo do bloco em relação ao início do corpo (px, sem zoom),
   * em coordenadas SEM espaçadores: quem mede o DOM com espaçadores presentes
   * deve subtrair a altura acumulada dos espaçadores acima do bloco.
   */
  top: number;
  /** offsetHeight do bloco (px, sem zoom). */
  height: number;
}

export interface PaginationMetrics {
  /** Altura útil do corpo por página (px). */
  usableHeightPx: number;
  /** Altura da zona morta entre áreas úteis de páginas consecutivas (px). */
  interPageGapPx: number;
}

export interface PageSpacer {
  /** Índice do bloco que deve ser empurrado para a próxima página. */
  beforeBlockIndex: number;
  /** Altura do espaçador (px). */
  heightPx: number;
}

export interface PageLayout {
  spacers: PageSpacer[];
  pageCount: number;
}

export function computePageLayout(
  blocks: BlockBox[],
  metrics: PaginationMetrics
): PageLayout {
  const { usableHeightPx, interPageGapPx } = metrics;
  const stride = usableHeightPx + interPageGapPx;
  const spacers: PageSpacer[] = [];
  let added = 0; // altura acumulada dos espaçadores já decididos
  let maxEnd = 0;

  blocks.forEach((block, index) => {
    let start = block.top + added;
    const page = Math.floor(start / stride);
    const regionStart = page * stride;
    const regionEnd = regionStart + usableHeightPx;
    const fitsInAPage = block.height <= usableHeightPx;
    const crossesBottom = start + block.height > regionEnd;

    // Empurra para a próxima página se o bloco começa na zona morta, ou se
    // cruzaria o rodapé e cabe inteiro numa página (blocos indivisíveis
    // maiores que a área útil ficam onde estão).
    if (start >= regionEnd || (crossesBottom && fitsInAPage && start > regionStart)) {
      const nextStart = (page + 1) * stride;
      const height = nextStart - start;
      spacers.push({ beforeBlockIndex: index, heightPx: height });
      added += height;
      start = nextStart;
    }

    maxEnd = Math.max(maxEnd, start + block.height);
  });

  const pageCount = Math.max(1, Math.floor(Math.max(0, maxEnd - 1) / stride) + 1);
  return { spacers, pageCount };
}

/** Atributo que marca os espaçadores de paginação no DOM do corpo. */
export const PAGE_SPACER_ATTR = 'data-page-spacer';

/** Cria o elemento espaçador não-editável inserido antes de um bloco empurrado. */
export function createSpacerElement(heightPx: number): HTMLElement {
  const el = document.createElement('div');
  el.setAttribute(PAGE_SPACER_ATTR, 'true');
  el.setAttribute('contenteditable', 'false');
  el.setAttribute('aria-hidden', 'true');
  el.style.height = `${heightPx}px`;
  el.style.userSelect = 'none';
  el.style.pointerEvents = 'none';
  return el;
}

/** Remove os espaçadores de paginação de um HTML de corpo (para salvar/getModel). */
export function stripPageSpacers(html: string): string {
  const tmp = document.createElement('div');
  tmp.innerHTML = html;
  tmp.querySelectorAll(`[${PAGE_SPACER_ATTR}]`).forEach((n) => n.remove());
  return tmp.innerHTML;
}
