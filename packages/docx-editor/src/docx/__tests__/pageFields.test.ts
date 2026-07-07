import {
  PAGE_NUMBER_TOKEN,
  TOTAL_PAGES_TOKEN,
  hasPageFieldTokens,
  injectPageFields,
} from '../pageFields';

describe('injectPageFields (tokens → campos PAGE/NUMPAGES do Word)', () => {
  const runXml =
    '<w:p><w:r><w:rPr><w:b/></w:rPr>' +
    `<w:t xml:space="preserve">Página ${PAGE_NUMBER_TOKEN} de ${TOTAL_PAGES_TOKEN}</w:t>` +
    '</w:r></w:p>';

  test('substitui os tokens por fldSimple PAGE e NUMPAGES', () => {
    const out = injectPageFields(runXml);
    expect(out).toContain('<w:fldSimple w:instr=" PAGE ">');
    expect(out).toContain('<w:fldSimple w:instr=" NUMPAGES ">');
    expect(out).not.toContain(PAGE_NUMBER_TOKEN);
    expect(out).not.toContain(TOTAL_PAGES_TOKEN);
  });

  test('preserva o texto ao redor dos tokens em runs separados', () => {
    const out = injectPageFields(runXml);
    expect(out).toContain('>Página <');
    expect(out).toContain('> de <');
  });

  test('copia a formatação (w:rPr) do run original para os runs do campo', () => {
    const out = injectPageFields(runXml);
    // O rPr com negrito deve aparecer nos runs divididos E dentro dos campos.
    const boldRuns = out.match(/<w:rPr><w:b\/><\/w:rPr>/g) ?? [];
    expect(boldRuns.length).toBeGreaterThanOrEqual(4); // antes, PAGE, meio, NUMPAGES
    expect(out).toMatch(/<w:fldSimple w:instr=" PAGE "><w:r><w:rPr><w:b\/><\/w:rPr>/);
  });

  test('run sem formatação também funciona', () => {
    const xml = `<w:p><w:r><w:t>${PAGE_NUMBER_TOKEN}</w:t></w:r></w:p>`;
    const out = injectPageFields(xml);
    expect(out).toContain('<w:fldSimple w:instr=" PAGE ">');
    expect(out).not.toContain(PAGE_NUMBER_TOKEN);
  });

  test('vários tokens repetidos no mesmo run são todos substituídos', () => {
    const xml =
      `<w:p><w:r><w:t>${PAGE_NUMBER_TOKEN}/${TOTAL_PAGES_TOKEN} — pg ${PAGE_NUMBER_TOKEN}</w:t></w:r></w:p>`;
    const out = injectPageFields(xml);
    expect(out).not.toContain(PAGE_NUMBER_TOKEN);
    expect(out).not.toContain(TOTAL_PAGES_TOKEN);
    expect((out.match(/<w:fldSimple w:instr=" PAGE ">/g) ?? []).length).toBe(2);
    expect((out.match(/<w:fldSimple w:instr=" NUMPAGES ">/g) ?? []).length).toBe(1);
  });

  test('funciona com o formato real do footer da lib (sem prefixo w:, rPr auto-fechado, com quebras de linha)', () => {
    const xml =
      '<ftr xmlns="http://schemas.openxmlformats.org/wordprocessingml/2006/main">\n' +
      '  <p>\n' +
      '    <r>\n' +
      '      <rPr/>\n' +
      `      <t xml:space="preserve">Página ${PAGE_NUMBER_TOKEN} de ${TOTAL_PAGES_TOKEN}</t>\n` +
      '    </r>\n' +
      '  </p>\n' +
      '</ftr>';
    const out = injectPageFields(xml);
    // Sem prefixo, o campo precisa declarar xmlns:w para o atributo w:instr.
    expect(out).toMatch(/<fldSimple xmlns:w="[^"]+" w:instr=" PAGE ">/);
    expect(out).toMatch(/<fldSimple xmlns:w="[^"]+" w:instr=" NUMPAGES ">/);
    expect(out).not.toContain(PAGE_NUMBER_TOKEN);
    expect(out).not.toContain(TOTAL_PAGES_TOKEN);
    expect(out).toContain('>Página <');
    expect(out).toContain('> de <');
  });

  test('não embaralha o XML quando há run anterior com formatação (regressão: docx corrompido)', () => {
    // Formato real: run de texto com rPr NÃO vazio antes do run com os tokens
    // (o rPr multi-linha permitia ao regex antigo "atravessar" runs).
    const xml =
      '<ftr xmlns="http://schemas.openxmlformats.org/wordprocessingml/2006/main">\n' +
      '  <p>\n' +
      '    <r><rPr>\n' +
      '        <sz xmlns:ns3="http://schemas.openxmlformats.org/wordprocessingml/2006/main" ns3:val="18"/>\n' +
      `      </rPr><t xml:space="preserve">Rua Uberaba, 370 Página ${PAGE_NUMBER_TOKEN} de ${TOTAL_PAGES_TOKEN}</t></r>\n` +
      '  </p>\n' +
      '</ftr>';
    const out = injectPageFields(xml);

    // Exatamente um campo de cada tipo, nada duplicado nem aninhado.
    expect((out.match(/<fldSimple/g) ?? []).length).toBe(2);
    expect((out.match(/w:instr=" PAGE "/g) ?? []).length).toBe(1);
    expect((out.match(/w:instr=" NUMPAGES "/g) ?? []).length).toBe(1);
    expect((out.match(/Rua Uberaba/g) ?? []).length).toBe(1);
    expect(out).not.toMatch(/<fldSimple[^>]*>(?:(?!<\/fldSimple>)[\s\S])*<fldSimple/);
    // Tags de run balanceadas.
    expect((out.match(/<r[ >]/g) ?? []).length).toBe(
      (out.match(/<\/r>/g) ?? []).length
    );
    expect(out).not.toContain(PAGE_NUMBER_TOKEN);
    expect(out).not.toContain(TOTAL_PAGES_TOKEN);
  });

  test('xml sem tokens sai intacto', () => {
    const xml = '<w:p><w:r><w:t>sem campos aqui</w:t></w:r></w:p>';
    expect(injectPageFields(xml)).toBe(xml);
  });
});

describe('hasPageFieldTokens', () => {
  test('detecta tokens em HTML', () => {
    expect(hasPageFieldTokens(`<p>Página ${PAGE_NUMBER_TOKEN}</p>`)).toBe(true);
    expect(hasPageFieldTokens(`<p>${TOTAL_PAGES_TOKEN}</p>`)).toBe(true);
    expect(hasPageFieldTokens('<p>nada</p>')).toBe(false);
    expect(hasPageFieldTokens(undefined)).toBe(false);
  });
});
