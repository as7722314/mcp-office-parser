import { readFile } from 'fs/promises';

export async function parseTxt(filePath) {
  const text = await readFile(filePath, 'utf-8');
  return { text };
}

export async function parseMd(filePath) {
  const text = await readFile(filePath, 'utf-8');
  return { text };
}

export async function parseCsv(filePath) {
  const raw = await readFile(filePath, 'utf-8');
  const data = [];
  let row = [];
  let field = '';
  let inQuote = false;
  let i = 0;

  while (i < raw.length) {
    const ch = raw[i];
    if (inQuote) {
      if (ch === '"') {
        if (raw[i + 1] === '"') {
          field += '"';
          i += 2;
          continue;
        }
        inQuote = false;
      } else {
        field += ch;
      }
    } else {
      if (ch === '"') {
        inQuote = true;
      } else if (ch === ',') {
        row.push(field);
        field = '';
      } else if (ch === '\r' && raw[i + 1] === '\n') {
        row.push(field);
        field = '';
        while (row.length > 0 && row[row.length - 1] === '') row.pop();
        data.push(row);
        row = [];
        i += 2;
        continue;
      } else if (ch === '\n') {
        row.push(field);
        field = '';
        while (row.length > 0 && row[row.length - 1] === '') row.pop();
        data.push(row);
        row = [];
      } else {
        field += ch;
      }
    }
    i++;
  }

  if (field || row.length > 0) {
    row.push(field);
    while (row.length > 0 && row[row.length - 1] === '') row.pop();
    if (row.length > 0) data.push(row);
  }

  const rowCount = data.length;
  const colCount = data.reduce((max, r) => Math.max(max, r.length), 0);
  return { data, rowCount, colCount };
}
