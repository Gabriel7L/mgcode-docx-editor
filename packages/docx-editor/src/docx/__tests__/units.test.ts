import {
  pxToTwips,
  twipsToPx,
  cmToTwips,
  inchesToTwips,
} from '../units';

describe('unit conversions (régua -> OOXML)', () => {
  test('96px equivale a 1 polegada (1440 twips)', () => {
    expect(pxToTwips(96)).toBe(1440);
  });

  test('1 polegada em cm (2.54) equivale a 1440 twips', () => {
    expect(cmToTwips(2.54)).toBe(1440);
  });

  test('1 polegada equivale a 1440 twips', () => {
    expect(inchesToTwips(1)).toBe(1440);
  });

  test('px -> twips -> px preserva o valor', () => {
    expect(twipsToPx(pxToTwips(192))).toBeCloseTo(192, 5);
  });
});
