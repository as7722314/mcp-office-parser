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

function extractText(xml) {
  let text = xml
    .replace(/<text:line-break\s*\/>/g, '\n')
    .replace(/<text:tab\s*\/>/g, '\t')
    .replace(/<text:s(\s[^>]*)?\s*\/>/g, (_, attrs) => {
      const m = (attrs || '').match(/text:c="(\d+)"/);
      return ' '.repeat(m ? parseInt(m[1], 10) : 1);
    })
    .replace(/<\/text:p>/g, '\n')
    .replace(/<\/text:h>/g, '\n');
  text = text.replace(/<[^>]+>/g, '');
  return decodeXmlEntities(text).replace(/\n{3,}/g, '\n\n').trim();
}

export async function parseOdt(filePath) {
  const buf = await readFile(filePath);
  const zip = await JSZip.loadAsync(buf);
  const contentXml = await zip.file('content.xml').async('string');
  const text = extractText(contentXml);
  return { text };
}

export async function parseOds(filePath, sheetName, maxRows = 1000) {
  const buf = await readFile(filePath);
  const zip = await JSZip.loadAsync(buf);
  const contentXml = await zip.file('content.xml').async('string');

  const parser = new XMLParser({
    ignoreAttributes: false,
    attributeNamePrefix: '@_',
    isArray: (name) => ['table:table','table:table-row','table:table-cell','table:covered-table-cell','text:p','draw:page'].includes(name),
    parseTagValue: false,
    trimValues: true,
  });
  const parsed = parser.parse(contentXml);

  const tables = parsed['office:document-content']?.['office:body']?.['office:spreadsheet']?.['table:table'] || [];

  let table = tables[0];
  if (sheetName) {
    const found = tables.find(t => t['@_table:name'] === sheetName);
    if (found) table = found;
  }

  const usedSheetName = table?.['@_table:name'] || 'Sheet1';
  const rows = table?.['table:table-row'] || [];

  function extractTextNode(node) {
    if (node === null || node === undefined) return '';
    if (typeof node === 'string') return node;
    if (typeof node === 'number') return String(node);
    if (typeof node === 'object') {
      if (node['#text'] !== undefined) return String(node['#text']);
      const values = Object.values(node).filter(v => typeof v === 'string' || typeof v === 'number');
      if (values.length > 0) return String(values[0]);
    }
    return '';
  }

  const data = [];
  let rowCount = 0;
  for (const row of rows) {
    if (maxRows && rowCount >= maxRows) break;
    const allCells = row['table:table-cell'] || [];
    const rowData = [];
    for (const cell of allCells) {
      const repeated = parseInt(cell['@_table:number-columns-repeated'] || '1', 10);
      const cap = Math.min(repeated, 50);
      const paragraphs = cell['text:p'] || [];
      const cellText = paragraphs.map(p => extractTextNode(p)).join('\n');
      for (let i = 0; i < cap; i++) {
        rowData.push(cellText);
      }
    }
    while (rowData.length > 0 && rowData[rowData.length - 1] === '') rowData.pop();
    data.push(rowData);
    rowCount++;
  }

  while (data.length > 0 && data[data.length - 1].length === 0) data.pop();

  const colCount = data.reduce((max, row) => Math.max(max, row.length), 0);
  return { sheetName: usedSheetName, data, rowCount: data.length, colCount };
}

export async function parseOdp(filePath) {
  const buf = await readFile(filePath);
  const zip = await JSZip.loadAsync(buf);
  const contentXml = await zip.file('content.xml').async('string');
  const slideCount = (contentXml.match(/<draw:page[\s>]/g) || []).length;
  const text = extractText(contentXml);
  return { text, slideCount };
}
