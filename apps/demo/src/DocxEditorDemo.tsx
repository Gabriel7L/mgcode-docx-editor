import { useRef, useState, type ChangeEvent } from 'react';
import { Box, Button, Typography } from '@mui/material';
import { DocxEditor, DocumentModel, DocxEditorHandle } from 'mgcode-docx-editor';

/** Espelha o fluxo de apps hospedeiras: arquivo -> base64 -> ArrayBuffer. */
function base64ToArrayBuffer(base64: string): ArrayBuffer {
  const binary = atob(base64);
  const bytes = new Uint8Array(binary.length);
  for (let i = 0; i < binary.length; i++) {
    bytes[i] = binary.charCodeAt(i);
  }
  return bytes.buffer;
}

const initialModel: DocumentModel = {
  header:
    '<p style="text-align:center"><strong>HOSPITAL FELÍCIO ROCHO</strong></p>',
  body:
    '<p><strong>Paciente:</strong> {{patientName}}</p>' +
    '<p><strong>Data de nascimento:</strong> {{patientBirthDate}} - {{patientAge}} anos</p>' +
    '<p><strong>Sexo:</strong> {{patientSex}}</p>' +
    '<p><strong>Data de liberação:</strong> {{examReleaseDate}}</p>',
  footer:
    '<p style="text-align:center;font-size:9pt">Rua Uberaba, 370 - Belo Horizonte/MG</p>',
  variables: [
    'patientName',
    'patientBirthDate',
    'patientAge',
    'patientSex',
    'examReleaseDate',
  ],
};

function DocxEditorDemo() {
  const editorRef = useRef<DocxEditorHandle>(null);
  const importInputRef = useRef<HTMLInputElement>(null);
  const [documentBuffer, setDocumentBuffer] = useState<ArrayBuffer | undefined>();

  const handleImportPicked = (e: ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    e.target.value = '';
    if (!file) return;
    const reader = new FileReader();
    reader.onload = () => {
      // dataURL: "data:application/...;base64,AAAA..." — só o trecho após a vírgula é o base64.
      const fileBase64 = String(reader.result).split(',')[1] ?? '';
      setDocumentBuffer(base64ToArrayBuffer(fileBase64));
    };
    reader.readAsDataURL(file);
  };

  const handleSave = async () => {
    const buffer = await editorRef.current?.save();
    if (!buffer || buffer.byteLength === 0) {
      // eslint-disable-next-line no-alert
      alert('Template vazio');
      return;
    }
    const blob = new Blob([buffer], {
      type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
    });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = 'template.docx';
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
    URL.revokeObjectURL(url);
  };

  return (
    <Box sx={{ height: '100vh', display: 'flex', flexDirection: 'column' }}>
      <Box
        sx={{
          display: 'flex',
          alignItems: 'center',
          justifyContent: 'space-between',
          px: 2,
          py: 1,
          borderBottom: 1,
          borderColor: 'divider',
        }}
      >
        <Typography variant="h6">Gerador de Template DOCX</Typography>
        <Box sx={{ display: 'flex', gap: 1 }}>
          <input
            ref={importInputRef}
            type="file"
            accept=".docx"
            style={{ display: 'none' }}
            onChange={handleImportPicked}
          />
          <Button variant="outlined" onClick={() => importInputRef.current?.click()}>
            Importar .docx
          </Button>
          <Button variant="contained" onClick={handleSave}>
            Salvar .docx
          </Button>
        </Box>
      </Box>
      <Box sx={{ flex: 1, minHeight: 0 }}>
        <DocxEditor
          ref={editorRef}
          documentBuffer={documentBuffer}
          document={initialModel}
          mode="editing"
          showToolbar
          showRuler
          showZoomControl
        />
      </Box>
    </Box>
  );
}

export default DocxEditorDemo;
