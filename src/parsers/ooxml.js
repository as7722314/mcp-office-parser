import JSZip from 'jszip';
import { XMLParser } from 'fast-xml-parser';
import { readFile } from 'fs/promises';

function decodeXmlEntities(str) {
  return str
    .replace(/&amp;/g, '&')
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&#(\d+);/g, (_, n) => String.fromCharCode(parseInt(n, 10)))
    .replace(/&#x([0-9a-fA-F]+);/g, (_, h) => String.fromCharCode(parseInt(h, 16)));
}

function colLetterToIndex(letters) {
  let index = 0;
  for (const ch of letters.toUpperCase()) {
    index = index * 26 + (ch.charCodeAt(0) - 64);
  }
  return index - 1;
}

export async function parseDocx(filePath) {
  const buf = await readFile(filePath);
  const zip = await JSZip.loadAsync(buf);
  const xml = await zip.file('word/document.xml').async('string');
  let text = xml
    .replace(/<\/w:p>/g, '\n')
    .replace(/<w:br[^/]*/g, '\n')
    .replace(/<[^>]+>/g, '');
  text = decodeXmlEntities(text);
  return { text };
}

const HEADING_MAP = {
  Heading1: '# ', heading1: '# ', Heading2: '## ', heading2: '## ',
  Heading3: '### ', heading3: '### ', Heading4: '#### ', heading4: '#### ',
  Heading5: '##### ', heading5: '##### ', Heading6: '###### ', heading6: '###### ',
  Title: '# ', Subtitle: '## ',
};

function extractRunsMarkdown(paraXml) {
  let result = '';
  const runRe = /<w:r[ >][\s\S]*?<\/w:r>/g;
  let runMatch;
  while ((runMatch = runRe.exec(paraXml)) !== null) {
    const runXml = runMatch[0];
    const isBold   = /<w:b\/>|<w:b w:val="1"|<w:b>/.test(runXml) && !/<w:b w:val="0"/.test(runXml);
    const isItalic = /<w:i\/>|<w:i w:val="1"|<w:i>/.test(runXml) && !/<w:i w:val="0"/.test(runXml);
    const textParts = [];
    const tRe = /<w:t[^>]*>([\s\S]*?)<\/w:t>/g;
    let tMatch;
    while ((tMatch = tRe.exec(runXml)) !== null) {
      textParts.push(decodeXmlEntities(tMatch[1]));
    }
    let text = textParts.join('');
    if (!text) continue;
    if (isBold && isItalic) text = `***${text}***`;
    else if (isBold)         text = `**${text}**`;
    else if (isItalic)       text = `*${text}*`;
    result += text;
  }
  return result;
}

function processPara(paraXml) {
  const styleMatch = paraXml.match(/<w:pStyle w:val="([^"]+)"/);
  const style = styleMatch ? styleMatch[1] : '';
  const isListItem = /<w:numPr>/.test(paraXml) && /<w:numId w:val="(?!0")/.test(paraXml);
  const ilvlMatch  = paraXml.match(/<w:ilvl w:val="(\d+)"/);
  const level      = ilvlMatch ? parseInt(ilvlMatch[1]) : 0;
  const lineText   = extractRunsMarkdown(paraXml);
  if (!lineText.trim()) return '';
  if (isListItem) return `${'  '.repeat(level)}- ${lineText}`;
  const prefix = HEADING_MAP[style] ?? '';
  return `${prefix}${lineText}`;
}

function processTable(tblXml) {
  const rows = [];
  const rowRe = /<w:tr[ >][\s\S]*?<\/w:tr>/g;
  let rowMatch;
  while ((rowMatch = rowRe.exec(tblXml)) !== null) {
    const cells = [];
    const cellRe = /<w:tc[ >][\s\S]*?<\/w:tc>/g;
    let cellMatch;
    while ((cellMatch = cellRe.exec(rowMatch[0])) !== null) {
      const cellText = extractRunsMarkdown(cellMatch[0]).trim();
      cells.push(cellText);
    }
    if (cells.length) rows.push(cells);
  }
  if (!rows.length) return '';
  const maxCols = rows.reduce((m, r) => Math.max(m, r.length), 0);
  const norm = rows.map(r => { while (r.length < maxCols) r.push(''); return r; });
  const [header, ...body] = norm;
  const colWidths = header.map((h, i) => Math.max(h.length, 3, ...body.map(r => r[i].length)));
  const pad = (s, w) => s.padEnd(w);
  const hRow = '| ' + header.map((h, i) => pad(h, colWidths[i])).join(' | ') + ' |';
  const div  = '| ' + colWidths.map(w => '-'.repeat(w)).join(' | ') + ' |';
  const dRows = body.map(r => '| ' + r.map((c, i) => pad(c, colWidths[i])).join(' | ') + ' |');
  return [hRow, div, ...dRows].join('\n');
}

export async function parseDocxToMarkdown(filePath) {
  const buf = await readFile(filePath);
  const zip = await JSZip.loadAsync(buf);
  const xml = await zip.file('word/document.xml').async('string');

  const bodyMatch = xml.match(/<w:body>([\s\S]*?)<\/w:body>/);
  const body = bodyMatch ? bodyMatch[1] : xml;

  // Replace tables with placeholders to avoid matching inner <w:p> elements
  const tables = [];
  const bodyWithPlaceholders = body.replace(/<w:tbl[ >][\s\S]*?<\/w:tbl>/g, (tbl) => {
    tables.push(processTable(tbl));
    return `\n__TABLE_${tables.length - 1}__\n`;
  });

  const lines = [];
  const elemRe = /(<w:p[ >][\s\S]*?<\/w:p>|__TABLE_\d+__)/g;
  let m;
  while ((m = elemRe.exec(bodyWithPlaceholders)) !== null) {
    const token = m[1];
    if (token.startsWith('__TABLE_')) {
      const idx = parseInt(token.match(/\d+/)[0]);
      lines.push('');
      lines.push(tables[idx]);
      lines.push('');
    } else {
      lines.push(processPara(token));
    }
  }

  return lines.join('\n').replace(/\n{3,}/g, '\n\n').trim();
}

export async function parseXlsx(filePath, sheetName, maxRows = 1000) {
  const buf = await readFile(filePath);
  const zip = await JSZip.loadAsync(buf);

  const parser = new XMLParser({
    ignoreAttributes: false,
    attributeNamePrefix: '@_',
    isArray: (name) => ['row','c','si','r','sheet'].includes(name),
    parseTagValue: false,
  });

  let sharedStrings = [];
  const ssFile = zip.file('xl/sharedStrings.xml');
  if (ssFile) {
    const ssXml = await ssFile.async('string');
    const ssParsed = parser.parse(ssXml);
    const sis = ssParsed['sst']?.['si'] || [];
    sharedStrings = sis.map(si => {
      if (si['t'] !== undefined) return String(si['t']);
      const rs = si['r'] || [];
      return rs.map(r => (r['t'] !== undefined ? String(r['t']) : '')).join('');
    });
  }

  const wbXml = await zip.file('xl/workbook.xml').async('string');
  const wbParsed = parser.parse(wbXml);
  const sheets = wbParsed['workbook']?.['sheets']?.['sheet'] || [];

  let sheetIndex = 1;
  if (sheetName) {
    const found = sheets.findIndex(s => s['@_name'] === sheetName);
    if (found >= 0) sheetIndex = found + 1;
  }
  const usedSheetName = sheets[sheetIndex - 1]?.['@_name'] || 'Sheet1';

  const wsXml = await zip.file(`xl/worksheets/sheet${sheetIndex}.xml`).async('string');
  const wsParsed = parser.parse(wsXml);
  const rows = wsParsed['worksheet']?.['sheetData']?.['row'] || [];

  const data = [];
  for (const row of rows) {
    if (maxRows && data.length >= maxRows) break;
    const cells = row['c'] || [];
    const rowData = [];
    for (const cell of cells) {
      const ref = cell['@_r'] || '';
      const colLetters = ref.replace(/[0-9]/g, '');
      const colIdx = colLetters ? colLetterToIndex(colLetters) : rowData.length;
      while (rowData.length < colIdx) rowData.push('');
      const type = cell['@_t'] || '';
      let value = '';
      if (type === 's') {
        const idx = parseInt(String(cell['v'] || '0'), 10);
        value = sharedStrings[idx] ?? '';
      } else if (type === 'b') {
        value = cell['v'] === '1' ? 'TRUE' : 'FALSE';
      } else if (type === 'inlineStr') {
        value = cell['is']?.['t'] ? String(cell['is']['t']) : '';
      } else {
        value = cell['v'] !== undefined ? String(cell['v']) : '';
      }
      rowData.push(value);
    }
    while (rowData.length > 0 && rowData[rowData.length - 1] === '') rowData.pop();
    data.push(rowData);
  }

  const colCount = data.reduce((max, row) => Math.max(max, row.length), 0);
  return { sheetName: usedSheetName, data, rowCount: data.length, colCount };
}

export async function parsePptx(filePath) {
  const buf = await readFile(filePath);
  const zip = await JSZip.loadAsync(buf);

  const slideFiles = Object.keys(zip.files)
    .filter(name => /^ppt\/slides\/slide\d+\.xml$/.test(name))
    .sort((a, b) => {
      const na = parseInt(a.match(/\d+/)[0]);
      const nb = parseInt(b.match(/\d+/)[0]);
      return na - nb;
    });

  const slideCount = slideFiles.length;
  const slideParts = [];

  for (let i = 0; i < slideFiles.length; i++) {
    const xml = await zip.file(slideFiles[i]).async('string');
    const texts = [];
    let match;
    const re = /<a:t[^>]*>([^<]*)<\/a:t>/g;
    while ((match = re.exec(xml)) !== null) {
      texts.push(decodeXmlEntities(match[1]));
    }
    slideParts.push(`\n--- Slide ${i + 1} ---\n${texts.join(' ')}`);
  }

  return { text: slideParts.join('\n'), slideCount };
}
