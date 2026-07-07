import { computePageLayout, BlockBox } from '../pagination';

/**
 * Convenção dos testes: área útil de corpo por página = 800px e "zona morta"
 * entre áreas úteis (rodapé + espaço entre páginas + cabeçalho) = 200px.
 * Logo, a área útil da página N (0-based) ocupa [N*1000, N*1000 + 800].
 */
const METRICS = { usableHeightPx: 800, interPageGapPx: 200 };

describe('computePageLayout (quebra de página por bloco)', () => {
  test('documento vazio ocupa 1 página, sem espaçadores', () => {
    const layout = computePageLayout([], METRICS);
    expect(layout.spacers).toEqual([]);
    expect(layout.pageCount).toBe(1);
  });

  test('conteúdo que cabe na área útil não gera espaçadores', () => {
    const blocks: BlockBox[] = [
      { top: 0, height: 300 },
      { top: 300, height: 400 },
    ];
    const layout = computePageLayout(blocks, METRICS);
    expect(layout.spacers).toEqual([]);
    expect(layout.pageCount).toBe(1);
  });

  test('bloco que cruzaria o rodapé é empurrado para o topo da página seguinte', () => {
    const blocks: BlockBox[] = [
      { top: 0, height: 700 },
      { top: 700, height: 200 }, // terminaria em 900 > 800
    ];
    const layout = computePageLayout(blocks, METRICS);
    // Espaçador antes do bloco 1 levando-o de 700 até 1000 (início da página 2).
    expect(layout.spacers).toEqual([{ beforeBlockIndex: 1, heightPx: 300 }]);
    expect(layout.pageCount).toBe(2);
  });

  test('bloco terminando exatamente no fim da área útil não quebra', () => {
    const blocks: BlockBox[] = [{ top: 0, height: 800 }];
    const layout = computePageLayout(blocks, METRICS);
    expect(layout.spacers).toEqual([]);
    expect(layout.pageCount).toBe(1);
  });

  test('bloco que começa exatamente no fim da área útil vai para a próxima página', () => {
    const blocks: BlockBox[] = [
      { top: 0, height: 800 },
      { top: 800, height: 100 },
    ];
    const layout = computePageLayout(blocks, METRICS);
    expect(layout.spacers).toEqual([{ beforeBlockIndex: 1, heightPx: 200 }]);
    expect(layout.pageCount).toBe(2);
  });

  test('bloco mais alto que a área útil fica onde está (não divisível) e o seguinte pula a zona morta', () => {
    const blocks: BlockBox[] = [
      { top: 0, height: 900 }, // maior que 800: não há página onde caiba
      { top: 900, height: 50 },
    ];
    const layout = computePageLayout(blocks, METRICS);
    expect(layout.spacers).toEqual([{ beforeBlockIndex: 1, heightPx: 100 }]);
    expect(layout.pageCount).toBe(2);
  });

  test('quebras acumuladas em documento de várias páginas', () => {
    const blocks: BlockBox[] = [
      { top: 0, height: 750 },
      { top: 750, height: 100 }, // quebra: espaçador 250 → começa em 1000
      { top: 850, height: 700 }, // ajustado: 1100..1800 (cabe exato na pág. 2)
      { top: 1550, height: 100 }, // ajustado: começa em 1800 (fim da área útil) → espaçador 200
    ];
    const layout = computePageLayout(blocks, METRICS);
    expect(layout.spacers).toEqual([
      { beforeBlockIndex: 1, heightPx: 250 },
      { beforeBlockIndex: 3, heightPx: 200 },
    ]);
    expect(layout.pageCount).toBe(3);
  });

  test('área útil maior (margens menores) evita a quebra', () => {
    const blocks: BlockBox[] = [
      { top: 0, height: 700 },
      { top: 700, height: 200 },
    ];
    const layout = computePageLayout(blocks, {
      usableHeightPx: 1000,
      interPageGapPx: 200,
    });
    expect(layout.spacers).toEqual([]);
    expect(layout.pageCount).toBe(1);
  });
});
