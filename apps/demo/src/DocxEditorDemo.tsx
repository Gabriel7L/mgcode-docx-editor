import { useRef } from 'react';
import { Box, Button, Typography } from '@mui/material';
import { DocxEditor, DocumentModel, DocxEditorHandle } from 'mgcode-docx-editor';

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
        <Button variant="contained" onClick={handleSave}>
          Salvar .docx
        </Button>
      </Box>
      <Box sx={{ flex: 1, minHeight: 0 }}>
        <DocxEditor
          ref={editorRef}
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
