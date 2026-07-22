/**
 * @vitest-environment node
 *
 * Repro temporária: {{examTitle}}/{{examBody}} somem no PDF final, mas
 * {{patientName}}/{{examDate}}/{{examReleaseDate}} (mesmo template) sobrevivem.
 * Objetivo: descobrir se o token já some no .docx exportado pelo editor
 * (bug em modelToDocx / html-to-docx) ou se sobrevive até aqui (bug seria
 * então no backend que preenche o mock e gera o PDF).
 */
import JSZip from 'jszip';
import { modelToDocx } from '../generate';
import { DocumentModel } from '../../types';

async function readPart(docx: ArrayBuffer, path: string): Promise<string> {
  const zip = await JSZip.loadAsync(docx);
  const file = zip.file(path);
  if (!file) throw new Error(`parte ausente: ${path}`);
  return file.async('string');
}

describe('repro: examTitle/examBody somem no save()', () => {
  test('layout com tabela 2 colunas + examTitle centralizado + examBody', async () => {
    const model: DocumentModel = {
      body: `
        <table>
          <tr>
            <td>Paciente: {{patientName}}</td>
            <td>Idade: {{patientAge}}</td>
          </tr>
          <tr>
            <td>DtNascimento: {{patientBirthDate}}</td>
            <td>Sexo: {{patientSex}}</td>
          </tr>
          <tr>
            <td>Data: {{examDate}}</td>
            <td>Liberação: {{examReleaseDate}}</td>
          </tr>
        </table>
        <p style="text-align: center">{{examTitle}}</p>
        <p>{{examBody}}</p>
      `,
    };

    const buf = await modelToDocx(model);
    const documentXml = await readPart(buf, 'word/document.xml');

    console.log('--- document.xml length ---', documentXml.length);
    console.log('contains patientName?', documentXml.includes('{{patientName}}'));
    console.log('contains examDate?', documentXml.includes('{{examDate}}'));
    console.log(
      'contains examReleaseDate?',
      documentXml.includes('{{examReleaseDate}}')
    );
    console.log('contains examTitle?', documentXml.includes('{{examTitle}}'));
    console.log('contains examBody?', documentXml.includes('{{examBody}}'));

    expect(documentXml).toContain('{{patientName}}');
    expect(documentXml).toContain('{{examTitle}}');
    expect(documentXml).toContain('{{examBody}}');
  });

  test('layout SEM tabela (so paragrafos) + examTitle centralizado + examBody', async () => {
    const model: DocumentModel = {
      body: `
        <p>Paciente: {{patientName}}</p>
        <p>Idade: {{patientAge}}</p>
        <p style="text-align: center">{{examTitle}}</p>
        <p>{{examBody}}</p>
      `,
    };

    const buf = await modelToDocx(model);
    const documentXml = await readPart(buf, 'word/document.xml');

    console.log('--- (sem tabela) contains examTitle?', documentXml.includes('{{examTitle}}'));
    console.log('--- (sem tabela) contains examBody?', documentXml.includes('{{examBody}}'));

    expect(documentXml).toContain('{{examTitle}}');
    expect(documentXml).toContain('{{examBody}}');
  });

  test('conteudo colado do Word (mso-*, <o:p>, class=MsoNormal) ao redor dos tokens', async () => {
    const model: DocumentModel = {
      body: `
        <p>Paciente: {{patientName}}</p>
        <p class="MsoNormal" align="center" style="text-align:center">
          <span style='font-size:14.0pt;font-family:"Arial",sans-serif;mso-bidi-font-family:Arial'>
            {{examTitle}}<o:p></o:p>
          </span>
        </p>
        <p class="MsoNormal" style="margin-bottom:0cm;line-height:normal">
          <span style='font-size:11.0pt;font-family:"Arial",sans-serif;mso-fareast-language:PT-BR'>
            {{examBody}}<o:p></o:p>
          </span>
        </p>
      `,
    };

    const buf = await modelToDocx(model);
    const documentXml = await readPart(buf, 'word/document.xml');

    console.log('--- (paste Word) contains examTitle?', documentXml.includes('{{examTitle}}'));
    console.log('--- (paste Word) contains examBody?', documentXml.includes('{{examBody}}'));
    console.log('--- (paste Word) document.xml (final 2000 chars) ---');
    console.log(documentXml.slice(-2000));

    expect(documentXml).toContain('{{examTitle}}');
    expect(documentXml).toContain('{{examBody}}');
  });

  const IMG_BASE64 =
    'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII=';

  test('CARACTERIZACAO (limitacao conhecida da lib): <font> perde o texto na exportacao', async () => {
    // HTML exato capturado via diagnostico (getModel() antes do save()) numa
    // sessao real que teve texto ao lado da imagem do cabecalho sumindo. A
    // causa: o setFontSize() do editor deixava a tag <font> (so trocava o
    // atributo size por style), e a @turbodocx/html-to-docx nao reconhece
    // <font> - descarta o texto (e a formatacao) do elemento silenciosamente.
    // O fix real e em editorCommands.ts (setFontSize agora troca a tag <font>
    // por <span>, ver editorCommands.test.ts) - este teste so documenta que a
    // lib de exportacao continua sem suporte a <font> (limitacao dela, nao
    // algo pra "consertar" aqui: qualquer <font> vindo de fora, ex. colar do
    // Word, ainda perderia o texto).
    const header =
      '<p style="text-align: left;">' +
      '<span style="font-size: 5pt">' +
      `<img src="data:image/png;base64,${IMG_BASE64}" style="width: 166px; height: 51px;">` +
      '&nbsp;</span>' +
      '<font style="font-size: 12pt;">asdasd asdas as ad</font>' +
      '</p>';

    const buf = await modelToDocx({ header, body: '<p>corpo</p>' });
    const zip = await JSZip.loadAsync(buf);
    const headerName = Object.keys(zip.files).find((n) => /word\/header\d*\.xml/.test(n));
    const headerXml = await zip.file(headerName as string)!.async('string');

    expect(headerXml).not.toContain('asdasd asdas as ad');
  });

  test('fix: mesmo cenario (imagem + texto formatado ao lado no cabecalho), com <span> em vez de <font>, preserva tudo', async () => {
    // Mesma estrutura do caso real de producao, mas com a saida que
    // setFontSize() agora produz (span, nao font) - prova que o cenario que
    // quebrava sobrevive integro apos o fix em editorCommands.ts.
    const header =
      '<p style="text-align: left;">' +
      '<span style="font-size: 5pt">' +
      `<img src="data:image/png;base64,${IMG_BASE64}" style="width: 166px; height: 51px;">` +
      '&nbsp;</span>' +
      '<span style="font-size: 12pt;">asdasd asdas as ad</span>' +
      '</p>';

    const buf = await modelToDocx({ header, body: '<p>corpo</p>' });
    const zip = await JSZip.loadAsync(buf);
    const headerName = Object.keys(zip.files).find((n) => /word\/header\d*\.xml/.test(n));
    expect(headerName).toBeDefined();
    const headerXml = await zip.file(headerName as string)!.async('string');

    expect(headerXml).toContain('asdasd asdas as ad');
    expect(headerXml).toMatch(/<w:drawing>|<drawing>/);
  });
});
