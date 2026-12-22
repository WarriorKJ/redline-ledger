import JSZip from 'jszip';

const CONTENT_TYPES_XML = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
  <Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>
  <Override PartName="/word/comments.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml"/>
  <Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>
  <Override PartName="/word/footnotes.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml"/>
  <Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>
</Types>`;

const ROOT_RELS_XML = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>
</Relationships>`;

const DOC_RELS_XML = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments" Target="comments.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml"/>
  <Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes" Target="footnotes.xml"/>
</Relationships>`;

const STYLES_XML = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:style w:type="paragraph" w:default="1" w:styleId="Normal">
    <w:name w:val="Normal"/>
  </w:style>
  <w:style w:type="paragraph" w:styleId="Title">
    <w:name w:val="Title"/>
  </w:style>
  <w:style w:type="paragraph" w:styleId="Heading1">
    <w:name w:val="Heading 1"/>
  </w:style>
  <w:style w:type="paragraph" w:styleId="Heading2">
    <w:name w:val="Heading 2"/>
  </w:style>
</w:styles>`;

const CORE_XML = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties"
  xmlns:dc="http://purl.org/dc/elements/1.1/"
  xmlns:dcterms="http://purl.org/dc/terms/"
  xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">
  <dc:title>Master Services Agreement — 2026 Renewal Draft</dc:title>
  <dc:creator>Claire Bennett</dc:creator>
  <cp:lastModifiedBy>Marcus Lindholm</cp:lastModifiedBy>
  <dcterms:created xsi:type="dcterms:W3CDTF">2026-10-02T09:15:00Z</dcterms:created>
  <dcterms:modified xsi:type="dcterms:W3CDTF">2026-10-14T16:42:00Z</dcterms:modified>
</cp:coreProperties>`;

const HEADER_XML = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:p>
    <w:r><w:t xml:space="preserve">CONFIDENTIAL — </w:t></w:r>
    <w:del w:id="101" w:author="Claire Bennett" w:date="2026-10-05T11:20:00Z">
      <w:r><w:delText xml:space="preserve">DRAFT v1.0</w:delText></w:r>
    </w:del>
    <w:ins w:id="102" w:author="Claire Bennett" w:date="2026-10-05T11:20:00Z">
      <w:r><w:t xml:space="preserve">NEGOTIATION DRAFT v2.3</w:t></w:r>
    </w:ins>
  </w:p>
</w:hdr>`;

const FOOTNOTES_XML = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:footnotes xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:footnote w:type="separator" w:id="-1">
    <w:p><w:r><w:separator/></w:r></w:p>
  </w:footnote>
  <w:footnote w:type="continuationSeparator" w:id="0">
    <w:p><w:r><w:continuationSeparator/></w:r></w:p>
  </w:footnote>
  <w:footnote w:id="1">
    <w:p>
      <w:r><w:t xml:space="preserve">Enterprise SLA credits apply only to unplanned downtime exceeding </w:t></w:r>
      <w:del w:id="201" w:author="David Okafor" w:date="2026-10-10T14:05:00Z">
        <w:r><w:delText xml:space="preserve">99.5% monthly availability</w:delText></w:r>
      </w:del>
      <w:ins w:id="202" w:author="David Okafor" w:date="2026-10-10T14:05:00Z">
        <w:r><w:t xml:space="preserve">99.9% monthly uptime excluding scheduled Sunday maintenance windows</w:t></w:r>
      </w:ins>
      <w:r><w:t xml:space="preserve">.</w:t></w:r>
    </w:p>
  </w:footnote>
</w:footnotes>`;

const COMMENTS_XML = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:comments xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:comment w:id="1" w:author="David Okafor" w:initials="DO" w:date="2026-10-08T10:12:00Z">
    <w:p><w:r><w:t>Our finance team requires Net 45 for invoices above $25,000. Please confirm whether your controller can sign off on this extension.</w:t></w:r></w:p>
  </w:comment>
  <w:comment w:id="2" w:author="Marcus Lindholm" w:initials="ML" w:date="2026-10-12T15:30:00Z">
    <w:p><w:r><w:t>We aligned the liability cap to 12 months of fees paid to match our board-approved risk template. Super-cap carve-out remains for data breaches.</w:t></w:r></w:p>
  </w:comment>
  <w:comment w:id="3" w:author="Claire Bennett" w:initials="CB" w:date="2026-10-14T16:40:00Z">
    <w:p><w:r><w:t>Flagging Delaware governing law per outside counsel recommendation before final signature.</w:t></w:r></w:p>
  </w:comment>
</w:comments>`;

const DOCUMENT_XML = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body>
    <w:p>
      <w:pPr><w:pStyle w:val="Title"/></w:pPr>
      <w:r><w:t>Master Services Agreement</w:t></w:r>
    </w:p>

    <w:p>
      <w:r><w:t xml:space="preserve">This Master Services Agreement (the "Agreement") is entered into as of </w:t></w:r>
      <w:del w:id="1" w:author="Claire Bennett" w:date="2026-10-05T09:42:00Z">
        <w:r><w:delText xml:space="preserve">October 1, 2026</w:delText></w:r>
      </w:del>
      <w:ins w:id="2" w:author="Claire Bennett" w:date="2026-10-05T09:42:00Z">
        <w:r><w:t xml:space="preserve">November 1, 2026</w:t></w:r>
      </w:ins>
      <w:r><w:t xml:space="preserve"> between Northwind Advisory Partners LLC ("Client") and </w:t></w:r>
      <w:del w:id="3" w:author="Claire Bennett" w:date="2026-10-05T09:45:00Z">
        <w:r><w:delText xml:space="preserve">Meridian Systems Inc.</w:delText></w:r>
      </w:del>
      <w:ins w:id="4" w:author="Claire Bennett" w:date="2026-10-05T09:45:00Z">
        <w:r><w:t xml:space="preserve">Meridian Cloud Solutions Inc.</w:t></w:r>
      </w:ins>
      <w:r><w:t xml:space="preserve"> ("Provider").</w:t></w:r>
    </w:p>

    <w:p>
      <w:pPr><w:pStyle w:val="Heading1"/></w:pPr>
      <w:r><w:t>1. Scope of Services and Deliverables</w:t></w:r>
    </w:p>

    <w:p>
      <w:r><w:t xml:space="preserve">Provider will deliver cloud infrastructure management, security patching, and </w:t></w:r>
      <w:ins w:id="5" w:author="David Okafor" w:date="2026-10-08T10:02:00Z">
        <w:r><w:t xml:space="preserve">quarterly disaster-recovery tabletop exercises </w:t></w:r>
      </w:ins>
      <w:r><w:t xml:space="preserve">continuous uptime monitoring for all production environments listed in Exhibit A. </w:t></w:r>
      <w:r>
        <w:rPr>
          <w:b/>
          <w:rPrChange w:id="6" w:author="Claire Bennett" w:date="2026-10-09T11:15:00Z">
            <w:rPr/>
          </w:rPrChange>
        </w:rPr>
        <w:t xml:space="preserve">All incident reports must be delivered within four (4) business hours.</w:t>
      </w:r>
    </w:p>

    <w:p>
      <w:pPr><w:pStyle w:val="Heading1"/></w:pPr>
      <w:r><w:t>2. Fees and Payment Terms</w:t></w:r>
    </w:p>

    <w:p>
      <w:r><w:t xml:space="preserve">Undisputed invoices shall be payable within </w:t></w:r>
      <w:commentRangeStart w:id="1"/>
      <w:del w:id="7" w:author="David Okafor" w:date="2026-10-08T10:11:00Z">
        <w:r><w:delText xml:space="preserve">thirty (30) calendar days</w:delText></w:r>
      </w:del>
      <w:ins w:id="8" w:author="David Okafor" w:date="2026-10-08T10:11:00Z">
        <w:r><w:t xml:space="preserve">forty-five (45) calendar days</w:t></w:r>
      </w:ins>
      <w:commentRangeEnd w:id="1"/>
      <w:r><w:commentReference w:id="1"/></w:r>
      <w:r><w:t xml:space="preserve"> of receipt. Late balances may accrue interest at </w:t></w:r>
      <w:del w:id="9" w:author="Marcus Lindholm" w:date="2026-10-11T13:20:00Z">
        <w:r><w:delText xml:space="preserve">1.5% per month</w:delText></w:r>
      </w:del>
      <w:ins w:id="10" w:author="Marcus Lindholm" w:date="2026-10-11T13:20:00Z">
        <w:r><w:t xml:space="preserve">0.75% per month (or the maximum permitted by law, if lower)</w:t></w:r>
      </w:ins>
      <w:r><w:t xml:space="preserve"> following written notice of delinquency.</w:t></w:r>
    </w:p>

    <w:tbl>
      <w:tr>
        <w:tc><w:p><w:r><w:t>Service Tier</w:t></w:r></w:p></w:tc>
        <w:tc><w:p><w:r><w:t>Monthly Retainer</w:t></w:r></w:p></w:tc>
        <w:tc><w:p><w:r><w:t>Response SLA</w:t></w:r></w:p></w:tc>
      </w:tr>
      <w:tr>
        <w:tc><w:p><w:r><w:t>Core Operations</w:t></w:r></w:p></w:tc>
        <w:tc>
          <w:p>
            <w:del w:id="11" w:author="Marcus Lindholm" w:date="2026-10-11T13:28:00Z">
              <w:r><w:delText xml:space="preserve">$18,500</w:delText></w:r>
            </w:del>
            <w:ins w:id="12" w:author="Marcus Lindholm" w:date="2026-10-11T13:28:00Z">
              <w:r><w:t xml:space="preserve">$16,900</w:t></w:r>
            </w:ins>
          </w:p>
        </w:tc>
        <w:tc><w:p><w:r><w:t>2 hours (24x7)</w:t></w:r></w:p></w:tc>
      </w:tr>
      <w:tr>
        <w:tc><w:p><w:r><w:t>Security Add-On</w:t></w:r></w:p></w:tc>
        <w:tc><w:p><w:r><w:t>$4,200</w:t></w:r></w:p></w:tc>
        <w:tc>
          <w:p>
            <w:del w:id="13" w:author="David Okafor" w:date="2026-10-10T14:00:00Z">
              <w:r><w:delText xml:space="preserve">4 hours (business)</w:delText></w:r>
            </w:del>
            <w:ins w:id="14" w:author="David Okafor" w:date="2026-10-10T14:00:00Z">
              <w:r><w:t xml:space="preserve">1 hour (critical severity)</w:t></w:r>
            </w:ins>
          </w:p>
        </w:tc>
      </w:tr>
    </w:tbl>

    <w:p>
      <w:pPr><w:pStyle w:val="Heading1"/></w:pPr>
      <w:r><w:t>3. Limitation of Liability</w:t></w:r>
    </w:p>

    <w:p>
      <w:r><w:t xml:space="preserve">Except for confidentiality breaches and willful misconduct, each party's aggregate liability arising under this Agreement shall not exceed </w:t></w:r>
      <w:commentRangeStart w:id="2"/>
      <w:del w:id="15" w:author="Marcus Lindholm" w:date="2026-10-12T15:28:00Z">
        <w:r><w:delText xml:space="preserve">the total fees paid in the preceding six (6) months</w:delText></w:r>
      </w:del>
      <w:ins w:id="16" w:author="Marcus Lindholm" w:date="2026-10-12T15:28:00Z">
        <w:r><w:t xml:space="preserve">the total fees paid or payable in the preceding twelve (12) months</w:t></w:r>
      </w:ins>
      <w:commentRangeEnd w:id="2"/>
      <w:r><w:commentReference w:id="2"/></w:r>
      <w:r><w:t xml:space="preserve">.</w:t></w:r>
    </w:p>

    <w:p>
      <w:r><w:t xml:space="preserve">In no event shall either party be liable for indirect, incidental, or consequential damages. </w:t></w:r>
      <w:moveFrom w:id="17" w:author="Claire Bennett" w:date="2026-10-13T09:05:00Z">
        <w:r><w:delText xml:space="preserve">Notice of any claim must be delivered in writing within ninety (90) days of discovery.</w:delText></w:r>
      </w:moveFrom>
    </w:p>

    <w:p>
      <w:pPr><w:pStyle w:val="Heading1"/></w:pPr>
      <w:r><w:t>4. Term, Termination, and Data Return</w:t></w:r>
    </w:p>

    <w:p>
      <w:pPr>
        <w:jc w:val="both"/>
        <w:pPrChange w:id="18" w:author="Marcus Lindholm" w:date="2026-10-12T15:40:00Z">
          <w:pPr><w:jc w:val="left"/></w:pPr>
        </w:pPrChange>
      </w:pPr>
      <w:r><w:t xml:space="preserve">Either party may terminate this Agreement for convenience upon </w:t></w:r>
      <w:del w:id="19" w:author="David Okafor" w:date="2026-10-13T11:50:00Z">
        <w:r><w:delText xml:space="preserve">ninety (90) days'</w:delText></w:r>
      </w:del>
      <w:ins w:id="20" w:author="David Okafor" w:date="2026-10-13T11:50:00Z">
        <w:r><w:t xml:space="preserve">sixty (60) days'</w:t></w:r>
      </w:ins>
      <w:r><w:t xml:space="preserve"> prior written notice. Upon expiration or termination, Provider shall export all Client Data in a standard machine-readable format within </w:t></w:r>
      <w:ins w:id="21" w:author="Claire Bennett" w:date="2026-10-13T09:08:00Z">
        <w:r><w:t xml:space="preserve">fifteen (15) business days and securely purge all residual backups within thirty (30) days. </w:t></w:r>
      </w:ins>
      <w:del w:id="22" w:author="Claire Bennett" w:date="2026-10-13T09:08:00Z">
        <w:r><w:delText xml:space="preserve">a commercially reasonable timeframe. </w:delText></w:r>
      </w:del>
      <w:moveTo w:id="23" w:author="Claire Bennett" w:date="2026-10-13T09:05:00Z">
        <w:r><w:t xml:space="preserve">Notice of any claim must be delivered in writing within ninety (90) days of discovery.</w:t></w:r>
      </w:moveTo>
    </w:p>

    <w:p>
      <w:pPr><w:pStyle w:val="Heading1"/></w:pPr>
      <w:r><w:t>5. Governing Law</w:t></w:r>
    </w:p>

    <w:p>
      <w:r><w:t xml:space="preserve">This Agreement shall be governed by and construed in accordance with the laws of the State of </w:t></w:r>
      <w:commentRangeStart w:id="3"/>
      <w:del w:id="24" w:author="Claire Bennett" w:date="2026-10-14T16:39:00Z">
        <w:r><w:delText xml:space="preserve">California</w:delText></w:r>
      </w:del>
      <w:ins w:id="25" w:author="Claire Bennett" w:date="2026-10-14T16:39:00Z">
        <w:r>
          <w:rPr><w:color w:val="1F4E79"/><w:sz w:val="22"/></w:rPr>
          <w:t xml:space="preserve">Delaware</w:t>
        </w:r>
      </w:ins>
      <w:commentRangeEnd w:id="3"/>
      <w:r><w:commentReference w:id="3"/></w:r>
      <w:r><w:t xml:space="preserve">, without regard to its conflict-of-laws principles.</w:t></w:r>
    </w:p>

    <w:sectPr>
      <w:headerReference w:type="default" r:id="rId3" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"/>
    </w:sectPr>
  </w:body>
</w:document>`;

export async function generateSampleDocxBuffer(): Promise<{ buffer: ArrayBuffer; fileName: string }> {
  const zip = new JSZip();
  zip.file('[Content_Types].xml', CONTENT_TYPES_XML);
  zip.file('_rels/.rels', ROOT_RELS_XML);
  zip.file('word/_rels/document.xml.rels', DOC_RELS_XML);
  zip.file('word/styles.xml', STYLES_XML);
  zip.file('docProps/core.xml', CORE_XML);
  zip.file('word/header1.xml', HEADER_XML);
  zip.file('word/footnotes.xml', FOOTNOTES_XML);
  zip.file('word/comments.xml', COMMENTS_XML);
  zip.file('word/document.xml', DOCUMENT_XML);

  const buffer = await zip.generateAsync({ type: 'arraybuffer' });
  return { buffer, fileName: 'MSA_Renewal_2026_Redlined.docx' };
}
