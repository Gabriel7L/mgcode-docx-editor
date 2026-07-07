import '@testing-library/jest-dom/vitest';

// jsdom não define TextEncoder/TextDecoder (o browser real define). Necessário
// para libs que fazem parsing binário (ex.: geração de .docx) nos testes.
import { TextEncoder, TextDecoder } from 'util';

if (typeof global.TextEncoder === 'undefined') {
  (global as unknown as { TextEncoder: typeof TextEncoder }).TextEncoder =
    TextEncoder;
}
if (typeof global.TextDecoder === 'undefined') {
  (global as unknown as { TextDecoder: typeof TextDecoder }).TextDecoder =
    TextDecoder as never;
}
