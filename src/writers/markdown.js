import { writeFile } from 'fs/promises';

export async function createMd(filePath, content) {
  await writeFile(filePath, content, 'utf-8');
}

export function textToMarkdown(text) {
  const paragraphs = text.split(/\n\s*\n/).filter(p => p.trim());
  if (paragraphs.length <= 1) return text;
  return paragraphs.map(p => p.trim()).join('\n\n');
}

export function tableToMarkdown(data) {
  if (!data || data.length === 0) return '';

  const maxCols = data.reduce((m, r) => Math.max(m, r.length), 0);
  const normalized = data.map(r => {
    const row = [...r];
    while (row.length < maxCols) row.push('');
    return row.map(c => String(c ?? ''));
  });

  const [header, ...rows] = normalized;
  const colWidths = header.map((h, i) =>
    Math.max(h.length, 3, ...rows.map(r => r[i].length))
  );

  const pad = (s, w) => s.padEnd(w);
  const headerRow = '| ' + header.map((h, i) => pad(h, colWidths[i])).join(' | ') + ' |';
  const divider   = '| ' + colWidths.map(w => '-'.repeat(w)).join(' | ') + ' |';
  const dataRows  = rows.map(r => '| ' + r.map((c, i) => pad(c, colWidths[i])).join(' | ') + ' |');

  return [headerRow, divider, ...dataRows].join('\n');
}
