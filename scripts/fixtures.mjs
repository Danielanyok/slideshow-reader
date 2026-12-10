import JSZip from 'jszip';

function escapeXml(value) {
  return String(value)
    .replaceAll('&', '&amp;')
    .replaceAll('<', '&lt;')
    .replaceAll('>', '&gt;');
}

function runs(parts) {
  return parts.map((part) => `<a:r><a:t>${escapeXml(part)}</a:t></a:r>`).join('');
}

function paragraphs(lines) {
  return lines
    .map((line) => {
      if (Array.isArray(line)) return `<a:p>${runs(line)}</a:p>`;
      return `<a:p><a:r><a:t>${escapeXml(line)}</a:t></a:r></a:p>`;
    })
    .join('');
}

function shape({ id, name, ph, lines }) {
  const nv = ph ? `<p:nvPr><p:ph type="${ph}"/></p:nvPr>` : '<p:nvPr/>';
  return `<p:sp>
    <p:nvSpPr><p:cNvPr id="${id}" name="${escapeXml(name)}"/><p:cNvSpPr/>${nv}</p:nvSpPr>
    <p:spPr/>
    <p:txBody><a:bodyPr/><a:lstStyle/>${paragraphs(lines)}</p:txBody>
  </p:sp>`;
}

function slideDocument(inner) {
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">
  <p:cSld><p:spTree>
    <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
    <p:grpSpPr/>
    ${inner}
  </p:spTree></p:cSld>
</p:sld>`;
}

const SLIDE_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide';
const NOTES_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesSlide';
const CHART_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart';
const DIAGRAM_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/diagramData';

function rels(entries) {
  const body = entries
    .map((entry) => `<Relationship Id="${entry.id}" Type="${entry.type}" Target="${entry.target}"/>`)
    .join('');
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${body}</Relationships>`;
}

export async function buildSamplePptx() {
  const slide1 = slideDocument([
    shape({ id: 2, name: 'Title', ph: 'title', lines: [['Wel', 'come']] }),
    shape({ id: 3, name: 'Body', ph: 'body', lines: ['This deck is read aloud in the browser.'] }),
    shape({ id: 4, name: 'Footer', ph: 'ftr', lines: ['Confidential'] }),
    shape({ id: 5, name: 'Number', ph: 'sldNum', lines: ['1'] }),
  ].join(''));

  const slide2 = slideDocument(shape({ id: 2, name: 'Number', ph: 'sldNum', lines: ['2'] }));

  const slide3 = slideDocument([
    shape({ id: 2, name: 'Title', ph: 'title', lines: ['Highlights'] }),
    shape({ id: 3, name: 'Subtitle', ph: 'subTitle', lines: ['Three things'] }),
    shape({ id: 4, name: 'Body', ph: 'body', lines: ['Sentences land on their own.', 'The highlight follows the voice.'] }),
    `<p:graphicFrame>
      <p:nvGraphicFramePr><p:cNvPr id="8" name="Table"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>
      <a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table">
        <a:tbl><a:tr>
          <a:tc><a:txBody><a:p><a:r><a:t>Word timing</a:t></a:r></a:p></a:txBody></a:tc>
          <a:tc><a:txBody><a:p><a:r><a:t>Stays in sync</a:t></a:r></a:p></a:txBody></a:tc>
        </a:tr></a:tbl>
      </a:graphicData></a:graphic>
    </p:graphicFrame>`,
    `<p:grpSp>
      <p:nvGrpSpPr><p:cNvPr id="9" name="Group"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
      <p:grpSpPr/>
      ${shape({ id: 10, name: 'Grouped', lines: ['Grouped caption'] })}
    </p:grpSp>`,
    `<mc:AlternateContent>
      <mc:Choice Requires="a">
        ${shape({ id: 11, name: 'Choice', lines: ['Shown text'] })}
      </mc:Choice>
      <mc:Fallback>
        ${shape({ id: 12, name: 'Fallback', lines: ['Hidden fallback'] })}
      </mc:Fallback>
    </mc:AlternateContent>`,
  ].join(''));

  const notes = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:notes xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld><p:spTree>
    <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
    <p:grpSpPr/>
    ${shape({ id: 2, name: 'Notes', ph: 'body', lines: ['Point out that nothing is uploaded.'] })}
    ${shape({ id: 3, name: 'Slide number', ph: 'sldNum', lines: ['1'] })}
  </p:spTree></p:cSld>
</p:notes>`;

  const chart = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
  <c:chart><c:title><c:tx><c:rich>
    <a:p><a:r><a:t>Chart label</a:t></a:r></a:p>
  </c:rich></c:tx></c:title></c:chart>
</c:chartSpace>`;

  const diagram = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<dgm:dataModel xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
  <dgm:ptLst><dgm:pt><dgm:t>
    <a:p><a:r><a:t>SmartArt point</a:t></a:r></a:p>
  </dgm:t></dgm:pt></dgm:ptLst>
</dgm:dataModel>`;

  const presentation = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:presentation xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <p:sldIdLst>
    <p:sldId id="256" r:id="rId2"/>
    <p:sldId id="257" r:id="rId3"/>
    <p:sldId id="258" r:id="rId4"/>
  </p:sldIdLst>
  <p:extLst>
    <p:ext uri="{521415D9-36F7-43E2-AB2F-B90AF26B5E84}">
      <p14:sectionLst xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main">
        <p14:section name="Opening" id="{00000000-0000-0000-0000-000000000001}">
          <p14:sldIdLst><p14:sldId id="256"/><p14:sldId id="257"/></p14:sldIdLst>
        </p14:section>
        <p14:section name="Details" id="{00000000-0000-0000-0000-000000000002}">
          <p14:sldIdLst><p14:sldId id="258"/></p14:sldIdLst>
        </p14:section>
        <p14:section name="Unused" id="{00000000-0000-0000-0000-000000000003}">
          <p14:sldIdLst/>
        </p14:section>
      </p14:sectionLst>
    </p:ext>
  </p:extLst>
</p:presentation>`;

  const zip = new JSZip();
  zip.file('ppt/presentation.xml', presentation);
  zip.file('ppt/_rels/presentation.xml.rels', rels([
    { id: 'rId2', type: SLIDE_NS, target: 'slides/slide1.xml' },
    { id: 'rId3', type: SLIDE_NS, target: 'slides/slide2.xml' },
    { id: 'rId4', type: SLIDE_NS, target: 'slides/slide3.xml' },
  ]));
  zip.file('ppt/slides/slide1.xml', slide1);
  zip.file('ppt/slides/_rels/slide1.xml.rels', rels([
    { id: 'rId1', type: NOTES_NS, target: '../notesSlides/notesSlide1.xml' },
  ]));
  zip.file('ppt/slides/slide2.xml', slide2);
  zip.file('ppt/slides/slide3.xml', slide3);
  zip.file('ppt/slides/_rels/slide3.xml.rels', rels([
    { id: 'rId5', type: CHART_NS, target: '../charts/chart1.xml' },
    { id: 'rId6', type: DIAGRAM_NS, target: '../diagrams/data1.xml' },
  ]));
  zip.file('ppt/notesSlides/notesSlide1.xml', notes);
  zip.file('ppt/charts/chart1.xml', chart);
  zip.file('ppt/diagrams/data1.xml', diagram);
  return zip.generateAsync({ type: 'uint8array' });
}

function pdfEscape(value) {
  return String(value).replaceAll('\\', '\\\\').replaceAll('(', '\\(').replaceAll(')', '\\)');
}

function pageStream(lines) {
  const commands = ['BT'];
  for (const line of lines) {
    commands.push(`/F1 ${line.size} Tf`);
    commands.push(`1 0 0 1 ${line.x} ${line.y} Tm`);
    commands.push(`(${pdfEscape(line.text)}) Tj`);
  }
  commands.push('ET');
  return commands.join('\n');
}

/** A small text-only PDF. Each page is a list of {text, x, y, size}. */
export function buildSamplePdf(pages = [
  [
    { text: 'Quarterly notes', x: 72, y: 720, size: 28 },
    { text: 'The first page is read while the words light up.', x: 72, y: 680, size: 14 },
  ],
  [],
  [
    { text: 'Last page', x: 72, y: 700, size: 18 },
    { text: 'Empty pages are skipped.', x: 72, y: 660, size: 14 },
  ],
]) {
  const objects = new Map();
  objects.set(1, '<< /Type /Catalog /Pages 2 0 R >>');
  objects.set(3, '<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>');
  const kids = [];
  let next = 4;
  for (const lines of pages) {
    const pageNum = next;
    const contentNum = next + 1;
    next += 2;
    kids.push(pageNum);
    const stream = pageStream(lines);
    objects.set(pageNum, `<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Resources << /Font << /F1 3 0 R >> >> /Contents ${contentNum} 0 R >>`);
    objects.set(contentNum, { stream });
  }
  objects.set(2, `<< /Type /Pages /Count ${kids.length} /Kids [${kids.map((n) => `${n} 0 R`).join(' ')}] >>`);

  let body = '%PDF-1.4\n';
  const max = next - 1;
  const offsets = [0];
  for (let i = 1; i <= max; i += 1) {
    offsets[i] = body.length;
    const obj = objects.get(i);
    if (obj && Object.prototype.hasOwnProperty.call(obj, 'stream')) {
      body += `${i} 0 obj\n<< /Length ${obj.stream.length} >>\nstream\n${obj.stream}\nendstream\nendobj\n`;
    } else {
      body += `${i} 0 obj\n${obj}\nendobj\n`;
    }
  }
  const xref = body.length;
  let table = `xref\n0 ${max + 1}\n0000000000 65535 f \n`;
  for (let i = 1; i <= max; i += 1) {
    table += `${String(offsets[i]).padStart(10, '0')} 00000 n \n`;
  }
  body += table;
  body += `trailer\n<< /Size ${max + 1} /Root 1 0 R >>\nstartxref\n${xref}\n%%EOF\n`;
  return new TextEncoder().encode(body);
}
