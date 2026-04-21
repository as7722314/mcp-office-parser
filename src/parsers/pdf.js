import { readFile } from 'fs/promises';

export async function parsePdf(filePath) {
  // Import from lib path to avoid pdf-parse loading test fixtures at module startup.
  // Pinned to ^1.1.1 for Node 18 compatibility (v2+ requires Node >=20).
  const { default: pdfParse } = await import('pdf-parse/lib/pdf-parse.js');
  const buffer = await readFile(filePath);
  const data = await pdfParse(buffer);
  return {
    text: data.text,
    pageCount: data.numpages,
  };
}
