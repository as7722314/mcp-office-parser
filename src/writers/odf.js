import JSZip from 'jszip';
import { writeFile } from 'fs/promises';
import { parseOdt } from '../parsers/odf.js';

function escapeXml(str) {
  return String(str)
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

function buildOdtContentXml(content) {
  const lines = content.split('\n');
  const paras = lines.map(line => `<text:p text:style-name="Standard">${escapeXml(line)}</text:p>`).join('\n');
  return `<?xml version="1.0" encoding="UTF-8"?>
<office:document-content
  xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0"
  xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0"
  xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0"
  office:version="1.3">
  <office:body>
    <office:text>
      ${paras}
    </office:text>
  </office:body>
</office:document-content>`;
}

const STYLES_XML = `<?xml version="1.0" encoding="UTF-8"?>
<office:document-styles
  xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0"
  xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0"
  office:version="1.3">
  <office:styles/>
</office:document-styles>`;

export async function createOdt(filePath, content) {
  const zip = new JSZip();
  zip.file('mimetype', 'application/vnd.oasis.opendocument.text', { compression: 'STORE' });
  zip.file('META-INF/manifest.xml', `<?xml version="1.0" encoding="UTF-8"?>
<manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0">
  <manifest:file-entry manifest:full-path="/" manifest:media-type="application/vnd.oasis.opendocument.text"/>
  <manifest:file-entry manifest:full-path="content.xml" manifest:media-type="text/xml"/>
  <manifest:file-entry manifest:full-path="styles.xml" manifest:media-type="text/xml"/>
</manifest:manifest>`);
  zip.file('content.xml', buildOdtContentXml(content));
  zip.file('styles.xml', STYLES_XML);
  const buf = await zip.generateAsync({ type: 'nodebuffer' });
  await writeFile(filePath, buf);
}

export async function createOds(filePath, data, sheetName = 'Sheet1') {
  const rows = data.map(row => {
    const cells = row.map(cell =>
      `<table:table-cell office:value-type="string"><text:p>${escapeXml(cell)}</text:p></table:table-cell>`
    ).join('');
    return `<table:table-row>${cells}</table:table-row>`;
  }).join('\n');

  const contentXml = `<?xml version="1.0" encoding="UTF-8"?>
<office:document-content
  xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0"
  xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0"
  xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0"
  office:version="1.3">
  <office:body>
    <office:spreadsheet>
      <table:table table:name="${escapeXml(sheetName)}">
        ${rows}
      </table:table>
    </office:spreadsheet>
  </office:body>
</office:document-content>`;

  const manifestXml = `<?xml version="1.0" encoding="UTF-8"?>
<manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0">
  <manifest:file-entry manifest:full-path="/" manifest:media-type="application/vnd.oasis.opendocument.spreadsheet"/>
  <manifest:file-entry manifest:full-path="content.xml" manifest:media-type="text/xml"/>
</manifest:manifest>`;

  const zip = new JSZip();
  zip.file('mimetype', 'application/vnd.oasis.opendocument.spreadsheet', { compression: 'STORE' });
  zip.file('META-INF/manifest.xml', manifestXml);
  zip.file('content.xml', contentXml);
  const buf = await zip.generateAsync({ type: 'nodebuffer' });
  await writeFile(filePath, buf);
}

function buildOdpContentXml(content) {
  const lines = content.split('\n');
  const paras = lines.map(l => `<text:p>${escapeXml(l)}</text:p>`).join('\n            ');
  return `<?xml version="1.0" encoding="UTF-8"?>
<office:document-content
  xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0"
  xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0"
  xmlns:presentation="urn:oasis:names:tc:opendocument:xmlns:presentation:1.0"
  xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0"
  xmlns:svg="urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0"
  office:version="1.3">
  <office:body>
    <office:presentation>
      <draw:page draw:name="Slide1" draw:style-name="dp1">
        <draw:frame presentation:class="body"
          svg:x="1.27cm" svg:y="0.64cm" svg:width="22cm" svg:height="14cm">
          <draw:text-box>
            ${paras}
          </draw:text-box>
        </draw:frame>
      </draw:page>
    </office:presentation>
  </office:body>
</office:document-content>`;
}

export async function createOdp(filePath, content) {
  const zip = new JSZip();
  zip.file('mimetype', 'application/vnd.oasis.opendocument.presentation', { compression: 'STORE' });
  zip.file('META-INF/manifest.xml', `<?xml version="1.0" encoding="UTF-8"?>
<manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0">
  <manifest:file-entry manifest:full-path="/" manifest:media-type="application/vnd.oasis.opendocument.presentation"/>
  <manifest:file-entry manifest:full-path="content.xml" manifest:media-type="text/xml"/>
</manifest:manifest>`);
  zip.file('content.xml', buildOdpContentXml(content));
  const buf = await zip.generateAsync({ type: 'nodebuffer' });
  await writeFile(filePath, buf);
}

export async function insertTextOdt(filePath, text, position = 'end') {
  let existingText = '';
  try {
    const result = await parseOdt(filePath);
    existingText = result.text;
  } catch {
    existingText = '';
  }

  let combined;
  if (position === 'start') combined = text + '\n' + existingText;
  else if (position === 'replace') combined = text;
  else combined = existingText + '\n' + text;

  await createOdt(filePath, combined);
}
