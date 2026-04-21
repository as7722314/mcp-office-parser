import { PDFDocument, StandardFonts, rgb } from 'pdf-lib';
import { writeFile } from 'fs/promises';

export async function createPdf(filePath, content) {
  const pdfDoc = await PDFDocument.create();
  const font = await pdfDoc.embedFont(StandardFonts.Helvetica);

  const fontSize = 11;
  const lineHeight = fontSize * 1.4;
  const margin = 50;
  const pageWidth = 595; // A4
  const pageHeight = 842;
  const contentWidth = pageWidth - margin * 2;
  const linesPerPage = Math.floor((pageHeight - margin * 2) / lineHeight);

  function wrapLine(line) {
    const words = line.split(' ');
    const wrapped = [];
    let current = '';
    for (const word of words) {
      const test = current ? current + ' ' + word : word;
      const width = font.widthOfTextAtSize(test, fontSize);
      if (width > contentWidth && current) {
        wrapped.push(current);
        current = word;
      } else {
        current = test;
      }
    }
    if (current) wrapped.push(current);
    return wrapped.length > 0 ? wrapped : [''];
  }

  const rawLines = content.split('\n');
  const allLines = [];
  for (const line of rawLines) {
    allLines.push(...wrapLine(line));
  }

  let page = pdfDoc.addPage([pageWidth, pageHeight]);
  let y = pageHeight - margin;
  let lineOnPage = 0;

  for (const line of allLines) {
    if (lineOnPage >= linesPerPage) {
      page = pdfDoc.addPage([pageWidth, pageHeight]);
      y = pageHeight - margin;
      lineOnPage = 0;
    }
    page.drawText(line, {
      x: margin,
      y: y - lineHeight,
      size: fontSize,
      font,
      color: rgb(0, 0, 0),
    });
    y -= lineHeight;
    lineOnPage++;
  }

  const pdfBytes = await pdfDoc.save();
  await writeFile(filePath, pdfBytes);
}
