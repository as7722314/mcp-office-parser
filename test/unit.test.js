import { describe, it, expect, beforeEach, afterEach } from 'vitest';
import { writeFile, unlink, readFile } from 'fs/promises';
import { join } from 'path';
import { tmpdir, homedir } from 'os';

import { textToMarkdown, tableToMarkdown } from '../src/writers/markdown.js';
import { parseCsv } from '../src/parsers/text.js';
import { assertSafePath, SAFE_ROOTS } from '../src/utils.js';
import { createOdp } from '../src/writers/odf.js';
import { insertTableDocx } from '../src/writers/ooxml.js';

// ─── tableToMarkdown ──────────────────────────────────────────────────────────

describe('tableToMarkdown', () => {
  it('renders a basic table', () => {
    const data = [['Name', 'Age'], ['Alice', '30'], ['Bob', '25']];
    const result = tableToMarkdown(data);
    // "Name" is padded to 5 chars (length of "Alice"); separator uses spaces around dashes
    expect(result).toContain('| Name  | Age |');
    expect(result).toContain('| ----- | --- |');
    expect(result).toContain('Alice');
    expect(result).toContain('Bob');
  });

  it('returns empty string for empty or null data', () => {
    expect(tableToMarkdown([])).toBe('');
    expect(tableToMarkdown(null)).toBe('');
  });

  it('renders header-only table (no data rows)', () => {
    const result = tableToMarkdown([['Col1', 'Col2']]);
    expect(result).toContain('| Col1 | Col2 |');
    expect(result).toContain('| ---- | ---- |');
  });

  it('pads all rows to the same column widths', () => {
    const data = [['H', 'LongHeader'], ['value', 'x']];
    const result = tableToMarkdown(data);
    const lines = result.split('\n');
    const lengths = lines.map(l => l.length);
    expect(Math.max(...lengths)).toBe(Math.min(...lengths));
  });

  it('handles missing cells in rows (normalises to max columns)', () => {
    const data = [['A', 'B', 'C'], ['only-one']];
    const result = tableToMarkdown(data);
    const lines = result.split('\n');
    // All lines must have the same number of pipe separators
    const pipes = lines.map(l => l.split('|').length);
    expect(Math.max(...pipes)).toBe(Math.min(...pipes));
  });
});

// ─── textToMarkdown ───────────────────────────────────────────────────────────

describe('textToMarkdown', () => {
  it('passes through single-paragraph text unchanged', () => {
    expect(textToMarkdown('Hello world')).toBe('Hello world');
  });

  it('trims and joins multi-paragraph text with double newlines', () => {
    const text = '  Para one  \n\nPara two\n\n  Para three  ';
    const result = textToMarkdown(text);
    expect(result).toContain('Para one');
    expect(result).toContain('Para two');
    expect(result).toContain('Para three');
    expect(result).toMatch(/Para one\s*\n\nPara two/);
  });

  it('returns text unchanged when no blank lines exist', () => {
    const text = 'line one\nline two\nline three';
    expect(textToMarkdown(text)).toBe(text);
  });
});

// ─── parseCsv ─────────────────────────────────────────────────────────────────

describe('parseCsv', () => {
  let tmpFile;

  beforeEach(() => {
    tmpFile = join(tmpdir(), `mcp-test-${Date.now()}.csv`);
  });

  afterEach(async () => {
    try { await unlink(tmpFile); } catch { /* ignore */ }
  });

  it('parses a basic CSV', async () => {
    await writeFile(tmpFile, 'a,b,c\n1,2,3\n', 'utf-8');
    const { data, rowCount, colCount } = await parseCsv(tmpFile);
    expect(rowCount).toBe(2);
    expect(colCount).toBe(3);
    expect(data[0]).toEqual(['a', 'b', 'c']);
    expect(data[1]).toEqual(['1', '2', '3']);
  });

  it('handles quoted fields containing commas', async () => {
    await writeFile(tmpFile, '"hello, world",value\n', 'utf-8');
    const { data } = await parseCsv(tmpFile);
    expect(data[0][0]).toBe('hello, world');
    expect(data[0][1]).toBe('value');
  });

  it('handles escaped double-quotes inside quoted fields', async () => {
    await writeFile(tmpFile, '"say ""hello""",world\n', 'utf-8');
    const { data } = await parseCsv(tmpFile);
    expect(data[0][0]).toBe('say "hello"');
    expect(data[0][1]).toBe('world');
  });

  it('handles CRLF line endings', async () => {
    await writeFile(tmpFile, Buffer.from('a,b\r\n1,2\r\n'));
    const { data, rowCount } = await parseCsv(tmpFile);
    expect(rowCount).toBe(2);
    expect(data[0]).toEqual(['a', 'b']);
    expect(data[1]).toEqual(['1', '2']);
  });

  it('trims trailing empty cells from each row', async () => {
    await writeFile(tmpFile, 'a,b,,\n', 'utf-8');
    const { data } = await parseCsv(tmpFile);
    expect(data[0]).toEqual(['a', 'b']);
  });

  it('handles an empty file gracefully', async () => {
    await writeFile(tmpFile, '', 'utf-8');
    const { data, rowCount, colCount } = await parseCsv(tmpFile);
    expect(rowCount).toBe(0);
    expect(colCount).toBe(0);
    expect(data).toEqual([]);
  });
});

// ─── assertSafePath ───────────────────────────────────────────────────────────

describe('assertSafePath', () => {
  it('SAFE_ROOTS includes the home directory', () => {
    const homeNorm = homedir().toLowerCase();
    expect(SAFE_ROOTS.some(r => homeNorm === r || homeNorm.startsWith(r))).toBe(true);
  });

  it('allows an existing file within cwd (package.json)', async () => {
    const safePath = join(process.cwd(), 'package.json');
    await expect(assertSafePath(safePath)).resolves.toBeUndefined();
  });

  it('allows a non-existent write path inside home directory', async () => {
    const safePath = join(homedir(), 'Documents', `mcp-test-${Date.now()}.txt`);
    await expect(assertSafePath(safePath)).resolves.toBeUndefined();
  });

  it('rejects a path outside all safe roots', async () => {
    const dangerPath = process.platform === 'win32'
      ? 'C:\\Windows\\System32\\drivers\\etc\\hosts'
      : '/etc/passwd';
    await expect(assertSafePath(dangerPath)).rejects.toThrow('Access denied');
  });
});

// ─── insertTableDocx ──────────────────────────────────────────────────────────

describe('insertTableDocx', () => {
  let tmpFile;

  beforeEach(() => {
    tmpFile = join(tmpdir(), `mcp-test-${Date.now()}.docx`);
  });

  afterEach(async () => {
    try { await unlink(tmpFile); } catch { /* ignore */ }
  });

  it('produces a valid ZIP with docx content type', async () => {
    await insertTableDocx(tmpFile, [['A', 'B'], ['1', '2']]);
    const buf = await readFile(tmpFile);
    expect(buf[0]).toBe(0x50);
    expect(buf[1]).toBe(0x4B);
    expect(buf.toString('utf8')).toContain('wordprocessingml.document');
  });

  it('content.xml contains <w:tbl>', async () => {
    await insertTableDocx(tmpFile, [['Name', 'Score'], ['Alice', '100']]);
    const buf = await readFile(tmpFile);
    expect(buf.toString('utf8')).toContain('w:tbl');
    expect(buf.toString('utf8')).toContain('Alice');
    expect(buf.toString('utf8')).toContain('Score');
  });

  it('XML-escapes special characters in cell content', async () => {
    await insertTableDocx(tmpFile, [['A & B', '<tag>', '"quoted"']]);
    const raw = (await readFile(tmpFile)).toString('utf8');
    expect(raw).toContain('&amp;');
    expect(raw).toContain('&lt;');
    expect(raw).toContain('&quot;');
    expect(raw).not.toContain('A & B');
  });

  it('position=start places table before paragraphs', async () => {
    await insertTableDocx(tmpFile, [['Col']], 'start');
    const raw = (await readFile(tmpFile)).toString('utf8');
    const tblPos = raw.indexOf('w:tbl');
    const paraPos = raw.indexOf('w:p');
    expect(tblPos).toBeLessThan(paraPos);
  });

  it('position=end places table after paragraphs', async () => {
    await insertTableDocx(tmpFile, [['Col']], 'end');
    const raw = (await readFile(tmpFile)).toString('utf8');
    const tblPos = raw.lastIndexOf('w:tbl');
    const paraPos = raw.indexOf('w:p');
    expect(paraPos).toBeLessThan(tblPos);
  });
});


describe('createOdp', () => {
  let tmpFile;

  beforeEach(() => {
    tmpFile = join(tmpdir(), `mcp-test-${Date.now()}.odp`);
  });

  afterEach(async () => {
    try { await unlink(tmpFile); } catch { /* ignore */ }
  });

  it('creates a valid ZIP file with correct ODP mimetype', async () => {
    await createOdp(tmpFile, 'Hello Presentation');
    const buf = await readFile(tmpFile);
    // ZIP magic bytes: PK (0x50 0x4B)
    expect(buf[0]).toBe(0x50);
    expect(buf[1]).toBe(0x4B);
    // ODP mimetype stored uncompressed at start of ZIP
    expect(buf.toString('utf8')).toContain('application/vnd.oasis.opendocument.presentation');
  });

  it('embeds text content inside draw:text-box in content.xml', async () => {
    await createOdp(tmpFile, 'Slide content here');
    const buf = await readFile(tmpFile);
    const raw = buf.toString('utf8');
    expect(raw).toContain('draw:text-box');
    expect(raw).toContain('Slide content here');
  });

  it('XML-escapes special characters in content', async () => {
    await createOdp(tmpFile, 'A & B < C > D "E"');
    const buf = await readFile(tmpFile);
    const raw = buf.toString('utf8');
    expect(raw).toContain('&amp;');
    expect(raw).toContain('&lt;');
    expect(raw).toContain('&gt;');
    expect(raw).not.toContain('A & B');
  });
});
