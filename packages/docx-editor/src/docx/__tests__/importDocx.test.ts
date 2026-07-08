/**
 * @vitest-environment node
 */
import JSZip from 'jszip';
import { modelToDocx } from '../generate';
import { bufferToModel } from '../importDocx';
import { PAGE_NUMBER_TOKEN, TOTAL_PAGES_TOKEN } from '../pageFields';
import { DocumentModel } from '../../types';

const RELATIONSHIPS_NS =
  'http://schemas.openxmlformats.org/package/2006/relationships';
const HEADER_REL_TYPE =
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships/header';

const EMPTY_RELS =
  `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
  `<Relationships xmlns="${RELATIONSHIPS_NS}"></Relationships>`;

/** Adiciona um <Relationship> a um XML de .rels existente. */
function addRelationship(
  relsXml: string,
  rel: { id: string; type: string; target: string }
): string {
  return relsXml.replace(
    '</Relationships>',
    `<Relationship Id="${rel.id}" Type="${rel.type}" Target="${rel.target}"/></Relationships>`
  );
}

/** Insere <w:headerReference>/<w:footerReference> no primeiro <w:sectPr> de document.xml. */
function addReference(
  documentXml: string,
  tag: 'headerReference' | 'footerReference',
  ref: { id: string; type: string }
): string {
  return documentXml.replace(
    '<w:sectPr>',
    `<w:sectPr><w:${tag} r:id="${ref.id}" w:type="${ref.type}"/>`
  );
}

describe('bufferToModel (import de .docx existente)', () => {
  test('recupera o texto do corpo de um .docx', async () => {
    const original: DocumentModel = {
      body: '<p>Paciente: {{patientName}}</p><p>Idade: {{patientAge}}</p>',
    };
    const buf = await modelToDocx(original);

    const model = await bufferToModel(buf);

    // O corpo importado deve conter o texto e os placeholders originais.
    expect(model.body).toContain('Paciente:');
    expect(model.body).toContain('{{patientName}}');
    expect(model.body).toContain('{{patientAge}}');
  });

  test('recupera cabeçalho e rodapé com imagens após reimportar um .docx exportado pelo próprio editor', async () => {
    const tinyPng =
      'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII=';
    const original: DocumentModel = {
      header: `<p>Cabeçalho<img src="data:image/png;base64,${tinyPng}" width="10" height="10"/></p>`,
      body: '<p>Corpo {{x}}</p>',
      footer: `<p>Rodapé<img src="data:image/png;base64,${tinyPng}" width="10" height="10"/></p>`,
    };
    const buf = await modelToDocx(original);

    const model = await bufferToModel(buf);

    expect(model.header).toContain('Cabeçalho');
    expect(model.header).toMatch(/<img[^>]+src="data:image\//);
    expect(model.footer).toContain('Rodapé');
    expect(model.footer).toMatch(/<img[^>]+src="data:image\//);
  });

  test('recupera apenas o cabeçalho quando o .docx não tem rodapé', async () => {
    const original: DocumentModel = {
      header: '<p>Só cabeçalho</p>',
      body: '<p>Corpo</p>',
    };
    const buf = await modelToDocx(original);

    const model = await bufferToModel(buf);

    expect(model.header).toContain('Só cabeçalho');
    expect(model.footer).toBeUndefined();
  });

  test('recupera os tokens de número de página/total de páginas do rodapé após reimportar', async () => {
    const original: DocumentModel = {
      body: '<p>Corpo</p>',
      footer: `<p>Página ${PAGE_NUMBER_TOKEN} de ${TOTAL_PAGES_TOKEN}</p>`,
    };
    const buf = await modelToDocx(original);

    const model = await bufferToModel(buf);

    expect(model.footer).toContain(PAGE_NUMBER_TOKEN);
    expect(model.footer).toContain(TOTAL_PAGES_TOKEN);
  });

  test('recupera um cabeçalho no formato do Word (namespaces declarados só na raiz, sem redeclarar por elemento)', async () => {
    // Diferente do @turbodocx/html-to-docx (que redeclara xmlns em cada
    // elemento, inclusive nos de imagem), o Word declara os namespaces uma
    // única vez, na raiz de <w:hdr> — inclusive os usados só por uma imagem
    // (w:drawing/wp:inline/a:graphic/pic:pic/r:embed). Isso deve continuar
    // funcionando (e a imagem deve sair como <img src="data:...">).
    const tinyPng =
      'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII=';
    const buf = await modelToDocx({ body: '<p>Corpo</p>' });
    const zip = await JSZip.loadAsync(buf);

    zip.file('word/media/wordStyleImage.png', tinyPng, { base64: true });

    const wordStyleHeaderXml =
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<w:hdr ' +
      'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" ' +
      'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" ' +
      'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" ' +
      'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" ' +
      'xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">' +
      '<w:p><w:r><w:t>Cabeçalho no formato do Word</w:t></w:r>' +
      '<w:r><w:drawing><wp:inline><wp:extent cx="9525" cy="9525"/>' +
      '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">' +
      '<pic:pic><pic:blipFill><a:blip r:embed="rId1"/></pic:blipFill></pic:pic>' +
      '</a:graphicData></a:graphic></wp:inline></w:drawing></w:r>' +
      '</w:p>' +
      '</w:hdr>';
    zip.file('word/header1.xml', wordStyleHeaderXml);
    zip.file(
      'word/_rels/header1.xml.rels',
      addRelationship(EMPTY_RELS, {
        id: 'rId1',
        type: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image',
        target: 'media/wordStyleImage.png',
      })
    );

    const documentXml = await zip.file('word/document.xml')!.async('string');
    zip.file(
      'word/document.xml',
      addReference(documentXml, 'headerReference', {
        id: 'rIdWordHeader',
        type: 'default',
      })
    );
    const documentRels = await zip
      .file('word/_rels/document.xml.rels')!
      .async('string');
    zip.file(
      'word/_rels/document.xml.rels',
      addRelationship(documentRels, {
        id: 'rIdWordHeader',
        type: HEADER_REL_TYPE,
        target: 'header1.xml',
      })
    );

    const patchedBuf = await zip.generateAsync({ type: 'arraybuffer' });

    const model = await bufferToModel(patchedBuf);

    expect(model.header).toContain('Cabeçalho no formato do Word');
    expect(model.header).toMatch(/<img[^>]+src="data:image\//);
    expect(model.body).toContain('Corpo');
  });

  test('não deixa um cabeçalho malformado derrubar a recuperação do corpo', async () => {
    const buf = await modelToDocx({ body: '<p>Corpo intacto</p>' });
    const zip = await JSZip.loadAsync(buf);

    // XML propositalmente quebrado (tags não fechadas).
    zip.file('word/header1.xml', '<hdr><p><r><t>sem fechamento');
    zip.file('word/_rels/header1.xml.rels', EMPTY_RELS);

    const documentXml = await zip.file('word/document.xml')!.async('string');
    zip.file(
      'word/document.xml',
      addReference(documentXml, 'headerReference', {
        id: 'rIdBroken',
        type: 'default',
      })
    );
    const documentRels = await zip
      .file('word/_rels/document.xml.rels')!
      .async('string');
    zip.file(
      'word/_rels/document.xml.rels',
      addRelationship(documentRels, {
        id: 'rIdBroken',
        type: HEADER_REL_TYPE,
        target: 'header1.xml',
      })
    );

    const patchedBuf = await zip.generateAsync({ type: 'arraybuffer' });

    const model = await bufferToModel(patchedBuf);

    expect(model.body).toContain('Corpo intacto');
    expect(model.header).toBeUndefined();
  });

  test('prefere o cabeçalho "default" mesmo quando um cabeçalho de primeira página vem antes no XML', async () => {
    const buf = await modelToDocx({ body: '<p>Corpo</p>' });
    const zip = await JSZip.loadAsync(buf);

    const makeHeader = (text: string) =>
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
      `<w:p><w:r><w:t>${text}</w:t></w:r></w:p></w:hdr>`;

    zip.file('word/header1.xml', makeHeader('Cabeçalho DEFAULT'));
    zip.file('word/_rels/header1.xml.rels', EMPTY_RELS);
    zip.file('word/header2.xml', makeHeader('Cabeçalho PRIMEIRA PÁGINA'));
    zip.file('word/_rels/header2.xml.rels', EMPTY_RELS);

    let documentXml = await zip.file('word/document.xml')!.async('string');
    // "first" é referenciado ANTES de "default" no XML de propósito — o
    // código deve escolher pelo w:type, não pela ordem/primeiro relacionamento.
    documentXml = addReference(documentXml, 'headerReference', {
      id: 'rIdFirst',
      type: 'first',
    });
    documentXml = addReference(documentXml, 'headerReference', {
      id: 'rIdDefault',
      type: 'default',
    });
    zip.file('word/document.xml', documentXml);

    let documentRels = await zip
      .file('word/_rels/document.xml.rels')!
      .async('string');
    documentRels = addRelationship(documentRels, {
      id: 'rIdFirst',
      type: HEADER_REL_TYPE,
      target: 'header2.xml',
    });
    documentRels = addRelationship(documentRels, {
      id: 'rIdDefault',
      type: HEADER_REL_TYPE,
      target: 'header1.xml',
    });
    zip.file('word/_rels/document.xml.rels', documentRels);

    const patchedBuf = await zip.generateAsync({ type: 'arraybuffer' });

    const model = await bufferToModel(patchedBuf);

    expect(model.header).toContain('Cabeçalho DEFAULT');
    expect(model.header).not.toContain('PRIMEIRA PÁGINA');
  });

  test('não inventa cabeçalho/rodapé quando o .docx original não tem nenhum', async () => {
    const original: DocumentModel = {
      body: '<p>Só corpo</p>',
    };
    const buf = await modelToDocx(original);

    const model = await bufferToModel(buf);

    expect(model.header).toBeUndefined();
    expect(model.footer).toBeUndefined();
  });

  test('mantém o alinhamento centralizado do corpo após reimportar', async () => {
    const original: DocumentModel = {
      body: '<p style="text-align: center">Texto centralizado</p>',
    };
    const buf = await modelToDocx(original);

    const model = await bufferToModel(buf);

    expect(model.body).toMatch(/text-align:\s*center/i);
  });

  test('mantém alinhamento à direita e justificado do corpo após reimportar', async () => {
    const original: DocumentModel = {
      body:
        '<p style="text-align: right">Texto à direita</p>' +
        '<p style="text-align: justify">Texto justificado</p>',
    };
    const buf = await modelToDocx(original);

    const model = await bufferToModel(buf);

    expect(model.body).toMatch(/text-align:\s*right/i);
    expect(model.body).toMatch(/text-align:\s*justify/i);
  });

  test('mantém alinhamento expresso como start/end (w:jc de alguns geradores além do Word)', async () => {
    const original: DocumentModel = {
      body: '<p style="text-align: right">Texto à direita</p>',
    };
    const buf = await modelToDocx(original);
    const zip = await JSZip.loadAsync(buf);
    const documentXml = await zip.file('word/document.xml')!.async('string');
    // Simula um gerador que usa "end" em vez de "right" (ambos válidos em w:jc).
    zip.file('word/document.xml', documentXml.replace('w:val="right"', 'w:val="end"'));
    const patchedBuf = await zip.generateAsync({ type: 'arraybuffer' });

    const model = await bufferToModel(patchedBuf);

    expect(model.body).toMatch(/text-align:\s*right/i);
  });

  test('mantém cores de texto distintas do corpo após reimportar', async () => {
    const original: DocumentModel = {
      body:
        '<p><span style="color: #ff0000">Texto vermelho</span></p>' +
        '<p><span style="color: #0000ff">Texto azul</span></p>',
    };
    const buf = await modelToDocx(original);

    const model = await bufferToModel(buf);

    expect(model.body).toMatch(/color:\s*#ff0000/i);
    expect(model.body).toMatch(/color:\s*#0000ff/i);
  });

  test('mantém sublinhado do corpo após reimportar', async () => {
    const original: DocumentModel = {
      body: '<p><span style="text-decoration: underline">Texto sublinhado</span></p>',
    };
    const buf = await modelToDocx(original);

    const model = await bufferToModel(buf);

    expect(model.body).toMatch(/<u>[^<]*Texto sublinhado[^<]*<\/u>/);
  });

  test('mantém a família da fonte do corpo após reimportar', async () => {
    const original: DocumentModel = {
      body: '<p><span style="font-family: Arial">Texto Arial</span></p>',
    };
    const buf = await modelToDocx(original);

    const model = await bufferToModel(buf);

    expect(model.body).toMatch(/font-family:\s*[^>]*Arial/i);
  });

  test('mantém cor e fonte juntas no mesmo texto após reimportar', async () => {
    const original: DocumentModel = {
      body:
        '<p><span style="color: #ff0000; font-family: Arial">Texto vermelho Arial</span></p>',
    };
    const buf = await modelToDocx(original);

    const model = await bufferToModel(buf);

    expect(model.body).toMatch(/color:\s*#ff0000/i);
    expect(model.body).toMatch(/font-family:\s*[^>]*Arial/i);
  });

  test('mantém alinhamento e cor do texto no rodapé após reimportar', async () => {
    const original: DocumentModel = {
      body: '<p>Corpo</p>',
      footer:
        '<p style="text-align: center">' +
        '<span style="color: #00ff00">Rodapé verde centralizado</span>' +
        '</p>',
    };
    const buf = await modelToDocx(original);

    const model = await bufferToModel(buf);

    expect(model.footer).toMatch(/text-align:\s*center/i);
    expect(model.footer).toMatch(/color:\s*#00ff00/i);
  });

  test('sempre fornece arrayBuffer ao mammoth (necessario no build de browser dos bundlers)', async () => {
    // O campo "browser" do package.json do mammoth troca o unzip do Node pelo
    // do navegador em qualquer app empacotada com webpack/vite — e a versão
    // de navegador só reconhece a chave `arrayBuffer`, nunca `buffer`. Como a
    // troca acontece na resolução do bundler (não em runtime), checar
    // `typeof Buffer` não basta: é preciso sempre enviar `arrayBuffer`.
    const mammoth = await import('mammoth');
    const spy = vi
      .spyOn(mammoth.default, 'convertToHtml')
      .mockResolvedValue({ value: '<p>ok</p>', messages: [] });

    const buf = await modelToDocx({ body: '<p>ok</p>' });
    await bufferToModel(buf);

    // O buffer é reempacotado (via JSZip) antes de chegar ao mammoth, então
    // não é mais o mesmo objeto de `buf` — o que importa é que a chave
    // `arrayBuffer` continue sendo enviada com um ArrayBuffer de verdade.
    expect(spy).toHaveBeenCalledWith(
      expect.objectContaining({ arrayBuffer: expect.any(ArrayBuffer) }),
      expect.anything()
    );

    spy.mockRestore();
  });
});
