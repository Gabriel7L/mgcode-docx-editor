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

  test('mantém itálico do corpo após reimportar', async () => {
    // Reproduz a marcação real do editor: execCommand('italic') com
    // styleWithCSS ligado gera `font-style: italic` num span, não uma tag
    // <em>/<i> semântica.
    const original: DocumentModel = {
      body: '<p><span style="font-style: italic">Texto italico</span></p>',
    };
    const buf = await modelToDocx(original);

    const model = await bufferToModel(buf);

    expect(model.body).toMatch(/<em>[^<]*Texto italico[^<]*<\/em>/);
  });

  test('mantém itálico do corpo quando o style usa aspas simples (HTML colado de outra origem)', async () => {
    const original: DocumentModel = {
      body: "<p><span style='font-style: italic'>Texto italico</span></p>",
    };
    const buf = await modelToDocx(original);

    const model = await bufferToModel(buf);

    expect(model.body).toMatch(/<em>[^<]*Texto italico[^<]*<\/em>/);
  });

  test('mantém itálico e cor juntos quando o itálico envolve um span aninhado', async () => {
    // Um span de itálico com um span de cor aninhado dentro é a forma mais
    // provável de gerar HTML no editor quando se combina formatação sobre
    // seleções parcialmente sobrepostas. Um regex non-greedy ingênuo (tipo
    // `<span[^>]*italic[^>]*>(.*?)</span>`) pararia no primeiro `</span>` —
    // o do span de cor aninhado — e deixaria " depois" fora do itálico.
    const original: DocumentModel = {
      body:
        '<p><span style="font-style: italic">antes ' +
        '<span style="color: #ff0000">colorido</span> depois</span></p>',
    };
    const buf = await modelToDocx(original);

    const model = await bufferToModel(buf);

    // O mammoth emite um <em> por run na reimportação (não um único <em>
    // contínuo envolvendo o span de cor aninhado) — mas as três partes do
    // texto ("antes", "colorido", "depois") continuam em itálico, e a cor
    // do span aninhado é preservada.
    expect(model.body).toMatch(/<em>antes\s*<\/em>/);
    expect(model.body).toMatch(
      /<span[^>]*style="color:\s*#ff0000"[^>]*><em>colorido<\/em><\/span>/i
    );
    expect(model.body).toMatch(/<em>\s*depois<\/em>/);
  });

  test('mantém itálico do rodapé após reimportar', async () => {
    const original: DocumentModel = {
      body: '<p>Corpo</p>',
      footer: '<p><span style="font-style: italic">Rodapé itálico</span></p>',
    };
    const buf = await modelToDocx(original);

    const model = await bufferToModel(buf);

    expect(model.footer).toMatch(/<em>[^<]*Rodapé itálico[^<]*<\/em>/);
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

  describe('tamanho de imagem (wp:extent) após reimportar', () => {
    const tinyPng =
      'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII=';

    /** Cabeçalho no formato do Word com uma imagem cujo <wp:inline>/<wp:anchor> é configurável. */
    async function wordStyleHeaderDocx(
      inlineContent: string,
      wrap: 'inline' | 'anchor' = 'inline'
    ): Promise<ArrayBuffer> {
      const buf = await modelToDocx({ body: '<p>Corpo</p>' });
      const zip = await JSZip.loadAsync(buf);
      zip.file('word/media/sized.png', tinyPng, { base64: true });
      zip.file(
        'word/header1.xml',
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
          '<w:hdr ' +
          'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" ' +
          'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" ' +
          'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" ' +
          'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" ' +
          'xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">' +
          `<w:p><w:r><w:drawing><wp:${wrap}>` +
          inlineContent +
          '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">' +
          '<pic:pic><pic:blipFill><a:blip r:embed="rId1"/></pic:blipFill></pic:pic>' +
          `</a:graphicData></a:graphic></wp:${wrap}></w:drawing></w:r></w:p>` +
          '</w:hdr>'
      );
      zip.file(
        'word/_rels/header1.xml.rels',
        addRelationship(EMPTY_RELS, {
          id: 'rId1',
          type: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image',
          target: 'media/sized.png',
        })
      );
      const documentXml = await zip.file('word/document.xml')!.async('string');
      zip.file(
        'word/document.xml',
        addReference(documentXml, 'headerReference', {
          id: 'rIdSized',
          type: 'default',
        })
      );
      const documentRels = await zip
        .file('word/_rels/document.xml.rels')!
        .async('string');
      zip.file(
        'word/_rels/document.xml.rels',
        addRelationship(documentRels, {
          id: 'rIdSized',
          type: HEADER_REL_TYPE,
          target: 'header1.xml',
        })
      );
      return zip.generateAsync({ type: 'arraybuffer' });
    }

    /** Style da primeira <img> do HTML (a ordem das declarações não importa). */
    const imgStyle = (html: string | undefined) =>
      /<img[^>]*style="([^"]*)"/i.exec(html ?? '')?.[1] ?? '';

    /** Afirma que a primeira <img> tem width e height (px) no style. */
    const expectImgSized = (html: string | undefined, w: number, h: number) => {
      expect(imgStyle(html)).toMatch(new RegExp(`width:\\s*${w}px`));
      expect(imgStyle(html)).toMatch(new RegExp(`height:\\s*${h}px`));
    };

    test('mantém o tamanho redimensionado da imagem do corpo', async () => {
      const original: DocumentModel = {
        body: `<p>Logo:</p><img src="data:image/png;base64,${tinyPng}" style="width:300px;height:200px">`,
      };
      const buf = await modelToDocx(original);

      const model = await bufferToModel(buf);

      expectImgSized(model.body, 300, 200);
      // A imagem original não tinha texto alternativo — não deve ganhar um.
      expect(model.body).not.toMatch(/<img[^>]*\salt=/);
    });

    test('mantém tamanhos distintos das imagens do cabeçalho e do rodapé', async () => {
      const original: DocumentModel = {
        header: `<p>Cab<img src="data:image/png;base64,${tinyPng}" style="width:120px;height:80px"></p>`,
        body: '<p>Corpo</p>',
        footer: `<p>Rod<img src="data:image/png;base64,${tinyPng}" style="width:60px;height:40px"></p>`,
      };
      const buf = await modelToDocx(original);

      const model = await bufferToModel(buf);

      expectImgSized(model.header, 120, 80);
      expectImgSized(model.footer, 60, 40);
    });

    test('aplica o wp:extent de um .docx no formato do Word preservando o texto alternativo', async () => {
      // 300×200 px = 2857500×1905000 EMU (1px = 9525 EMU).
      const patchedBuf = await wordStyleHeaderDocx(
        '<wp:extent cx="2857500" cy="1905000"/>' +
          '<wp:docPr id="1" name="Imagem 1" descr="Logo do hospital"/>'
      );

      const model = await bufferToModel(patchedBuf);

      expectImgSized(model.header, 300, 200);
      expect(model.header).toMatch(/<img[^>]*alt="Logo do hospital"/);
    });

    test('aplica o wp:extent quando o wp:docPr não tem descr, sem inventar alt', async () => {
      const patchedBuf = await wordStyleHeaderDocx(
        '<wp:extent cx="2857500" cy="1905000"/>' +
          '<wp:docPr id="1" name="Imagem 1"/>'
      );

      const model = await bufferToModel(patchedBuf);

      expectImgSized(model.header, 300, 200);
      expect(model.header).not.toMatch(/<img[^>]*\salt=/);
    });

    test('aplica o wp:extent preservando o title como alt (fallback do mammoth quando não há descr)', async () => {
      const patchedBuf = await wordStyleHeaderDocx(
        '<wp:extent cx="2857500" cy="1905000"/>' +
          '<wp:docPr id="1" name="Imagem 1" title="Logo"/>'
      );

      const model = await bufferToModel(patchedBuf);

      expectImgSized(model.header, 300, 200);
      expect(model.header).toMatch(/<img[^>]*alt="Logo"/);
    });

    test('aplica o wp:extent também em imagem flutuante (wp:anchor)', async () => {
      const patchedBuf = await wordStyleHeaderDocx(
        '<wp:extent cx="2857500" cy="1905000"/>' +
          '<wp:docPr id="1" name="Imagem 1"/>',
        'anchor'
      );

      const model = await bufferToModel(patchedBuf);

      expectImgSized(model.header, 300, 200);
    });

    test('importa sem tamanho (e sem quebrar) um drawing sem wp:extent', async () => {
      const patchedBuf = await wordStyleHeaderDocx(
        '<wp:docPr id="1" name="Imagem 1"/>'
      );

      const model = await bufferToModel(patchedBuf);

      expect(model.header).toMatch(/<img[^>]+src="data:image\//);
      expect(model.header).not.toMatch(/<img[^>]*width/i);
    });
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

  describe('linhas visíveis de tabela após reimportar', () => {
    // O mammoth não lê w:tcBorders/w:tblBorders (formatação direta de borda de
    // tabela/célula) em nenhuma hipótese -- não é um caso de "recuperar dado
    // existente" como cor/fonte/alinhamento (ver comentário de
    // `injectDirectRunStyleRefs`); o dado nunca chega a entrar na árvore do
    // documento do mammoth. Por isso o import aplica uma borda padrão
    // (mesmo visual que `insertTableIntoRegion` já usa ao criar tabela pela
    // toolbar) em vez de tentar recuperar a borda original.

    /** Style do primeiro elemento que casa com `selector` (regex já escapada) no HTML. */
    const firstStyle = (html: string | undefined, tagPattern: string) =>
      new RegExp(`<${tagPattern}\\b[^>]*\\sstyle="([^"]*)"`, 'i').exec(
        html ?? ''
      )?.[1] ?? '';

    test('tabela do corpo ganha bordas visíveis nas células e na tabela', async () => {
      const original: DocumentModel = {
        body:
          '<table><tr><td>a1</td><td>b1</td></tr><tr><td>a2</td><td>b2</td></tr></table>',
      };
      const buf = await modelToDocx(original);

      const model = await bufferToModel(buf);

      expect(firstStyle(model.body, 'table')).toMatch(/border-collapse:\s*collapse/i);
      expect(firstStyle(model.body, 'td')).toMatch(/border:\s*1px\s*solid\s*#000000/i);
    });

    test('tabela do cabeçalho ganha bordas visíveis (mesmo caminho de partToHtml usado por header/footer)', async () => {
      const original: DocumentModel = {
        header: '<table><tr><td>H1</td><td>H2</td></tr></table>',
        body: '<p>Corpo</p>',
      };
      const buf = await modelToDocx(original);

      const model = await bufferToModel(buf);

      expect(firstStyle(model.header, 'table')).toMatch(/border-collapse:\s*collapse/i);
      expect(firstStyle(model.header, 'td')).toMatch(/border:\s*1px\s*solid\s*#000000/i);
    });

    test('célula mesclada (colspan) mantém o colspan e ainda ganha borda visível', async () => {
      const original: DocumentModel = {
        body:
          '<table><tr><td colspan="2">mesclada</td></tr><tr><td>a2</td><td>b2</td></tr></table>',
      };
      const buf = await modelToDocx(original);

      const model = await bufferToModel(buf);

      const mergedCell = /<td([^>]*colspan="2"[^>]*)>/i.exec(model.body ?? '');
      expect(mergedCell).not.toBeNull();
      expect(mergedCell?.[1]).toMatch(/style="[^"]*border:\s*1px\s*solid\s*#000000/i);
    });
  });
});
