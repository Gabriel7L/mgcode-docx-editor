/**
 * @vitest-environment node
 */
import { modelToDocx } from '../generate';
import { bufferToModel } from '../importDocx';
import { DocumentModel } from '../../types';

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
});
