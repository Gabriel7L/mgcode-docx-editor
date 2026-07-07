/**
 * @vitest-environment node
 */
import JSZip from 'jszip';
import mammoth from 'mammoth';
import { modelToDocx } from '../generate';
import { DocumentModel } from '../../types';

async function readPart(docx: ArrayBuffer, path: string): Promise<string> {
  const zip = await JSZip.loadAsync(docx);
  const file = zip.file(path);
  if (!file) throw new Error(`parte ausente: ${path}`);
  return file.async('string');
}

describe('modelToDocx (save -> .docx)', () => {
  test('gera um .docx válido (zip com word/document.xml)', async () => {
    const model: DocumentModel = { body: '<p>Ola mundo</p>' };
    const buf = await modelToDocx(model);
    const zip = await JSZip.loadAsync(buf);
    expect(zip.file('word/document.xml')).not.toBeNull();
    expect(zip.file('[Content_Types].xml')).not.toBeNull();
  });

  test('preserva o texto do corpo (round-trip via mammoth)', async () => {
    const model: DocumentModel = {
      body: '<p>Paciente: {{patientName}}</p><p>Sexo: {{patientSex}}</p>',
    };
    const buf = await modelToDocx(model);
    const { value: text } = await mammoth.extractRawText({
      buffer: Buffer.from(buf),
    });
    expect(text).toContain('Paciente:');
    expect(text).toContain('Sexo:');
  });

  test('mantem o placeholder {{patientName}} contiguo (compat LibreOffice/docxtemplater)', async () => {
    const model: DocumentModel = { body: '<p>Paciente: {{patientName}}</p>' };
    const buf = await modelToDocx(model);
    const documentXml = await readPart(buf, 'word/document.xml');
    // O token NAO pode ser quebrado por tags de run entre as chaves/nome.
    expect(documentXml).toContain('{{patientName}}');
  });

  test('exporta a pagina em A4 (w:pgSz 11906x16838 twips)', async () => {
    const model: DocumentModel = { body: '<p>corpo</p>' };
    const buf = await modelToDocx(model);
    const documentXml = await readPart(buf, 'word/document.xml');
    expect(documentXml).toMatch(/<w:pgSz[^>]*\bw:w="11906"/);
    expect(documentXml).toMatch(/<w:pgSz[^>]*\bw:h="16838"/);
  });

  test('cabecalho e rodape viram partes header/footer do Word', async () => {
    const model: DocumentModel = {
      header: '<p>HOSPITAL FELICIO ROCHO</p>',
      body: '<p>corpo</p>',
      footer: '<p>Rua Exemplo, 123</p>',
    };
    const buf = await modelToDocx(model);
    const zip = await JSZip.loadAsync(buf);
    const headerName = Object.keys(zip.files).find((n) =>
      /word\/header\d*\.xml/.test(n)
    );
    const footerName = Object.keys(zip.files).find((n) =>
      /word\/footer\d*\.xml/.test(n)
    );
    expect(headerName).toBeDefined();
    expect(footerName).toBeDefined();
    const headerXml = await zip.file(headerName as string)!.async('string');
    const footerXml = await zip.file(footerName as string)!.async('string');
    expect(headerXml).toContain('HOSPITAL FELICIO ROCHO');
    expect(footerXml).toContain('Rua Exemplo, 123');
  });
});

describe('modelToDocx com campos de página no rodapé', () => {
  test('[[PAGINA]]/[[TOTAL_PAGINAS]] viram campos PAGE/NUMPAGES no footer do Word', async () => {
    const model: DocumentModel = {
      body: '<p>corpo</p>',
      footer: '<p>Página [[PAGINA]] de [[TOTAL_PAGINAS]]</p>',
    };
    const buf = await modelToDocx(model);
    const zip = await JSZip.loadAsync(buf);
    const footerName = Object.keys(zip.files).find((n) =>
      /word\/footer\d*\.xml/.test(n)
    );
    expect(footerName).toBeDefined();
    const footerXml = await zip.file(footerName as string)!.async('string');
    expect(footerXml).toMatch(/<(?:w:)?fldSimple[^>]*\bw:instr=" PAGE ">/);
    expect(footerXml).toMatch(/<(?:w:)?fldSimple[^>]*\bw:instr=" NUMPAGES ">/);
    expect(footerXml).not.toContain('[[PAGINA]]');
    expect(footerXml).not.toContain('[[TOTAL_PAGINAS]]');
    // O texto ao redor dos campos permanece.
    expect(footerXml).toContain('Página');
    expect(footerXml).toContain('de');
  });

  test('sem tokens o documento sai sem campos e sem alteração', async () => {
    const model: DocumentModel = {
      body: '<p>corpo</p>',
      footer: '<p>Rodapé comum</p>',
    };
    const buf = await modelToDocx(model);
    const zip = await JSZip.loadAsync(buf);
    const footerName = Object.keys(zip.files).find((n) =>
      /word\/footer\d*\.xml/.test(n)
    );
    const footerXml = await zip.file(footerName as string)!.async('string');
    expect(footerXml).not.toMatch(/fldSimple/);
    expect(footerXml).toContain('Rodapé comum');
  });
});

describe('modelToDocx com imagens', () => {
  // PNG 1x1 valido (transparente).
  const PNG_1PX =
    'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==';
  const modelWithImage: DocumentModel = {
    body: `<p>Logo:</p><img src="data:image/png;base64,${PNG_1PX}">`,
  };

  async function mediaParts(docx: ArrayBuffer): Promise<string[]> {
    const zip = await JSZip.loadAsync(docx);
    return Object.keys(zip.files).filter((n) => n.startsWith('word/media/'));
  }

  test('imagem base64 do corpo vira parte word/media no .docx', async () => {
    const buf = await modelToDocx(modelWithImage);
    const media = await mediaParts(buf);
    expect(media.length).toBeGreaterThan(0);
    const documentXml = await readPart(buf, 'word/document.xml');
    expect(documentXml).toContain('<w:drawing>');
  });

  test('o tamanho da imagem (style width/height em px) é respeitado no .docx', async () => {
    // Contrato do resize do editor: gravar style width/height muda o wp:extent.
    const at = (w: number, h: number): DocumentModel => ({
      body: `<img src="data:image/png;base64,${PNG_1PX}" style="width:${w}px;height:${h}px">`,
    });
    const small = await modelToDocx(at(150, 100));
    const smallXml = await readPart(small, 'word/document.xml');
    // 1px = 9525 EMU
    expect(smallXml).toContain('<wp:extent cx="1428750" cy="952500"/>');

    const large = await modelToDocx(at(300, 200));
    const largeXml = await readPart(large, 'word/document.xml');
    expect(largeXml).toContain('<wp:extent cx="2857500" cy="1905000"/>');
  });

  test('salva imagem mesmo sem o global Buffer (ambiente browser)', async () => {
    // O CRA/webpack 5 nao fornece Buffer no browser; simulamos removendo o global.
    const originalBuffer = (globalThis as any).Buffer;
    delete (globalThis as any).Buffer;
    let buf: ArrayBuffer;
    try {
      buf = await modelToDocx(modelWithImage);
    } finally {
      (globalThis as any).Buffer = originalBuffer;
    }
    expect(buf.byteLength).toBeGreaterThan(0);
    const media = await mediaParts(buf);
    expect(media.length).toBeGreaterThan(0);
    const documentXml = await readPart(buf, 'word/document.xml');
    expect(documentXml).toContain('<w:drawing>');
  });
});
