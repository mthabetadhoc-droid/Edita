/* ==========================================================================
   PURE-JS NATIVE MICROSOFT EXCEL (.XLSX) GENERATOR — ZERO DEPENDENCIES
   Generates genuine OOXML .xlsx workbooks with:
   - Multiple styled sheets (Executive Summary + Chain/Branch + Detailed Data)
   - Branded Edita × Adhoc Navy/Gold headers, borders, zebra striping
   - Color-coded performance tier cells (Green / Blue / Amber / Rose)
   - Real numeric percentage formats (0.0%), AutoFilter, Frozen Header Panes
   ========================================================================== */

(function (global) {
  'use strict';

  // Precompute CRC32 table for valid ZIP archives
  const CRC_TABLE = new Uint32Array(256);
  for (let n = 0; n < 256; n++) {
    let c = n;
    for (let k = 0; k < 8; k++) {
      c = (c & 1) ? (0xEDB88320 ^ (c >>> 1)) : (c >>> 1);
    }
    CRC_TABLE[n] = c >>> 0;
  }

  function crc32(bytes) {
    let c = 0xFFFFFFFF;
    for (let i = 0; i < bytes.length; i++) {
      c = CRC_TABLE[(c ^ bytes[i]) & 0xFF] ^ (c >>> 8);
    }
    return (c ^ 0xFFFFFFFF) >>> 0;
  }

  const textEncoder = new TextEncoder();

  function buildZip(entries) {
    // entries: [{ name: string, data: Uint8Array }]
    const localParts = [];
    const centralParts = [];
    let offset = 0;

    for (let i = 0; i < entries.length; i++) {
      const nameBytes = textEncoder.encode(entries[i].name);
      const data = entries[i].data;
      const crc = crc32(data);
      const len = data.length;

      // Local File Header (30 bytes + name)
      const lh = new Uint8Array(30 + nameBytes.length);
      const lv = new DataView(lh.buffer);
      lv.setUint32(0, 0x04034B50, true); // Signature
      lv.setUint16(4, 20, true);         // Version needed
      lv.setUint16(6, 0x0800, true);     // UTF-8 filename flag
      lv.setUint16(8, 0, true);          // Compression method: 0 (STORE)
      lv.setUint16(10, 0, true);         // Mod time
      lv.setUint16(12, 0x5821, true);    // Mod date
      lv.setUint32(14, crc, true);
      lv.setUint32(18, len, true);
      lv.setUint32(22, len, true);
      lv.setUint16(26, nameBytes.length, true);
      lv.setUint16(28, 0, true);
      lh.set(nameBytes, 30);

      localParts.push(lh, data);

      // Central Directory Header (46 bytes + name)
      const ch = new Uint8Array(46 + nameBytes.length);
      const cv = new DataView(ch.buffer);
      cv.setUint32(0, 0x02014B50, true);
      cv.setUint16(4, 20, true);
      cv.setUint16(6, 20, true);
      cv.setUint16(8, 0x0800, true);
      cv.setUint16(10, 0, true);
      cv.setUint16(12, 0, true);
      cv.setUint16(14, 0x5821, true);
      cv.setUint32(16, crc, true);
      cv.setUint32(20, len, true);
      cv.setUint32(24, len, true);
      cv.setUint16(28, nameBytes.length, true);
      cv.setUint16(30, 0, true);
      cv.setUint16(32, 0, true);
      cv.setUint16(34, 0, true);
      cv.setUint16(36, 0, true);
      cv.setUint32(38, 0, true);
      cv.setUint32(42, offset, true);
      ch.set(nameBytes, 46);

      centralParts.push(ch);
      offset += lh.length + len;
    }

    let centralSize = 0;
    for (let i = 0; i < centralParts.length; i++) centralSize += centralParts[i].length;

    // End of Central Directory (22 bytes)
    const eocd = new Uint8Array(22);
    const ev = new DataView(eocd.buffer);
    ev.setUint32(0, 0x06054B50, true);
    ev.setUint16(4, 0, true);
    ev.setUint16(6, 0, true);
    ev.setUint16(8, entries.length, true);
    ev.setUint16(10, entries.length, true);
    ev.setUint32(12, centralSize, true);
    ev.setUint32(16, offset, true);
    ev.setUint16(20, 0, true);

    const totalLen = offset + centralSize + 22;
    const out = new Uint8Array(totalLen);
    let pos = 0;
    for (let i = 0; i < localParts.length; i++) { out.set(localParts[i], pos); pos += localParts[i].length; }
    for (let i = 0; i < centralParts.length; i++) { out.set(centralParts[i], pos); pos += centralParts[i].length; }
    out.set(eocd, pos);
    return out;
  }

  function escXml(s) {
    return String(s === null || s === undefined ? '' : s)
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;');
  }

  function colName(idx) {
    let name = '';
    let n = idx + 1;
    while (n > 0) {
      const rem = (n - 1) % 26;
      name = String.fromCharCode(65 + rem) + name;
      n = Math.floor((n - 1) / 26);
    }
    return name;
  }

  /* Style Index Map (styles.xml):
     0  = Default body
     1  = Title Banner (Navy #0F172A, White Bold 14pt)
     2  = Subtitle Banner (Soft Amber #FEF3C7, Dark Amber #92400E Bold 10pt)
     3  = Table Header (Slate Navy #1E293B, White Bold 10.5pt, Centered)
     4  = Section Header (Soft Blue #E0F2FE, Navy Bold 11pt)
     5  = Body Text Regular (Bordered)
     6  = Body Text Zebra (#F8FAFC, Bordered)
     7  = Body Bold Text (Bordered)
     8  = Number Integer (#,##0, Bordered)
     9  = Number Integer Zebra (#,##0, #F8FAFC, Bordered)
     10 = Percent Regular (0.0%, Bordered)
     11 = Percent Zebra (0.0%, #F8FAFC, Bordered)
     12 = Tier Excellent (Green fill #D1FAE5, Dark Green #065F46 Bold, 0.0%)
     13 = Tier Good (Blue fill #DBEAFE, Dark Blue #1E40AF Bold, 0.0%)
     14 = Tier Watch (Amber fill #FEF3C7, Dark Amber #92400E Bold, 0.0%)
     15 = Tier Alert (Rose fill #FFE4E6, Dark Red #9F1239 Bold, 0.0%)
     16 = KPI Value Big Percent (Bold 13pt, 0.0%, Light Gold #FFFBEB, Centered)
     17 = KPI Label (Bold 10pt, Slate #334155, #F1F5F9)
     18 = Tier Text Excellent (Green #D1FAE5 / #065F46 Bold Centered)
     19 = Tier Text Good (Blue #DBEAFE / #1E40AF Bold Centered)
     20 = Tier Text Watch (Amber #FEF3C7 / #92400E Bold Centered)
     21 = Tier Text Alert (Rose #FFE4E6 / #9F1239 Bold Centered)
  */
  const STYLES_XML = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <numFmts count="2">
    <numFmt numFmtId="164" formatCode="0.0%"/>
    <numFmt numFmtId="165" formatCode="#,##0"/>
  </numFmts>
  <fonts count="10">
    <font><sz val="10"/><color rgb="FF0F172A"/><name val="Calibri"/></font>
    <font><b/><sz val="14"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font>
    <font><b/><sz val="10"/><color rgb="FF92400E"/><name val="Calibri"/></font>
    <font><b/><sz val="10.5"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font>
    <font><b/><sz val="11"/><color rgb="FF0F172A"/><name val="Calibri"/></font>
    <font><b/><sz val="10"/><color rgb="FF0F172A"/><name val="Calibri"/></font>
    <font><b/><sz val="10"/><color rgb="FF065F46"/><name val="Calibri"/></font>
    <font><b/><sz val="10"/><color rgb="FF1E40AF"/><name val="Calibri"/></font>
    <font><b/><sz val="10"/><color rgb="FF9F1239"/><name val="Calibri"/></font>
    <font><b/><sz val="13"/><color rgb="FF0F172A"/><name val="Calibri"/></font>
  </fonts>
  <fills count="11">
    <fill><patternFill patternType="none"/></fill>
    <fill><patternFill patternType="gray125"/></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FF0F172A"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFFEF3C7"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FF1E293B"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFE0F2FE"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFF8FAFC"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFD1FAE5"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFDBEAFE"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFFFE4E6"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFFFFBEB"/></patternFill></fill>
  </fills>
  <borders count="2">
    <border><left/><right/><top/><bottom/><diagonal/></border>
    <border>
      <left style="thin"><color rgb="FFCBD5E1"/></left>
      <right style="thin"><color rgb="FFCBD5E1"/></right>
      <top style="thin"><color rgb="FFCBD5E1"/></top>
      <bottom style="thin"><color rgb="FFCBD5E1"/></bottom>
      <diagonal/>
    </border>
  </borders>
  <cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
  <cellXfs count="22">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>
    <xf numFmtId="0" fontId="1" fillId="2" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
    <xf numFmtId="0" fontId="2" fillId="3" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>
    <xf numFmtId="0" fontId="3" fillId="4" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>
    <xf numFmtId="0" fontId="4" fillId="5" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="left" vertical="center"/></xf>
    <xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyBorder="1" applyAlignment="1"><alignment vertical="center"/></xf>
    <xf numFmtId="0" fontId="0" fillId="6" borderId="1" xfId="0" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="center"/></xf>
    <xf numFmtId="0" fontId="5" fillId="0" borderId="1" xfId="0" applyFont="1" applyBorder="1" applyAlignment="1"><alignment vertical="center"/></xf>
    <xf numFmtId="165" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="center"/></xf>
    <xf numFmtId="165" fontId="0" fillId="6" borderId="1" xfId="0" applyNumberFormat="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="center"/></xf>
    <xf numFmtId="164" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
    <xf numFmtId="164" fontId="0" fillId="6" borderId="1" xfId="0" applyNumberFormat="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
    <xf numFmtId="164" fontId="6" fillId="7" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
    <xf numFmtId="164" fontId="7" fillId="8" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
    <xf numFmtId="164" fontId="2" fillId="3" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
    <xf numFmtId="164" fontId="8" fillId="9" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
    <xf numFmtId="164" fontId="9" fillId="10" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
    <xf numFmtId="0" fontId="5" fillId="6" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="center"/></xf>
    <xf numFmtId="0" fontId="6" fillId="7" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
    <xf numFmtId="0" fontId="7" fillId="8" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
    <xf numFmtId="0" fontId="2" fillId="3" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
    <xf numFmtId="0" fontId="8" fillId="9" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
  </cellXfs>
</styleSheet>`;

  function buildSheetXml(spec) {
    // spec: { cols: [widths], rows: [{ height, cells: [{ v, t:'s'|'n', s: styleId }] }], merges: ['A1:G1'], autoFilter: 'A1:H100', freezeRow: 1, rtl: false }
    const parts = [];
    parts.push('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>');
    parts.push('<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">');

    // Sheet views (freeze pane + optional RTL)
    const rtlAttr = spec.rtl ? ' rightToLeft="1"' : '';
    if (spec.freezeRow) {
      parts.push(`<sheetViews><sheetView workbookViewId="0"${rtlAttr}><pane ySplit="${spec.freezeRow}" topLeftCell="A${spec.freezeRow + 1}" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews>`);
    } else {
      parts.push(`<sheetViews><sheetView workbookViewId="0"${rtlAttr}/></sheetViews>`);
    }

    if (spec.cols && spec.cols.length) {
      parts.push('<cols>');
      for (let i = 0; i < spec.cols.length; i++) {
        parts.push(`<col min="${i + 1}" max="${i + 1}" width="${spec.cols[i]}" customWidth="1"/>`);
      }
      parts.push('</cols>');
    }

    parts.push('<sheetData>');
    for (let r = 0; r < spec.rows.length; r++) {
      const row = spec.rows[r];
      const rNum = r + 1;
      const ht = row.height ? ` ht="${row.height}" customHeight="1"` : '';
      parts.push(`<row r="${rNum}"${ht}>`);
      const cells = row.cells || [];
      for (let c = 0; c < cells.length; c++) {
        const cell = cells[c];
        if (!cell) continue;
        const ref = colName(c) + rNum;
        const st = cell.s !== undefined ? ` s="${cell.s}"` : '';
        if (cell.t === 'n' && cell.v !== null && cell.v !== undefined && !Number.isNaN(Number(cell.v))) {
          parts.push(`<c r="${ref}"${st}><v>${Number(cell.v)}</v></c>`);
        } else {
          parts.push(`<c r="${ref}" t="inlineStr"${st}><is><t>${escXml(cell.v)}</t></is></c>`);
        }
      }
      parts.push('</row>');
    }
    parts.push('</sheetData>');

    if (spec.autoFilter) {
      parts.push(`<autoFilter ref="${spec.autoFilter}"/>`);
    }
    if (spec.merges && spec.merges.length) {
      parts.push(`<mergeCells count="${spec.merges.length}">`);
      for (let i = 0; i < spec.merges.length; i++) {
        parts.push(`<mergeCell ref="${spec.merges[i]}"/>`);
      }
      parts.push('</mergeCells>');
    }

    parts.push('</worksheet>');
    return parts.join('');
  }

  function tierPctStyle(v) {
    if (v === null || v === undefined || Number.isNaN(v)) return 10;
    if (v >= 0.80) return 12;
    if (v >= 0.60) return 13;
    if (v >= 0.40) return 14;
    return 15;
  }

  function tierStatus(v, lang) {
    if (v === null || v === undefined || Number.isNaN(v)) return { label: '—', s: 5 };
    if (v >= 0.80) return { label: lang === 'ar' ? 'ممتاز (≥80%)' : 'Excellent (≥80%)', s: 18 };
    if (v >= 0.60) return { label: lang === 'ar' ? 'جيد جداً (60-79%)' : 'Strong (60-79%)', s: 19 };
    if (v >= 0.40) return { label: lang === 'ar' ? 'متوسط (40-59%)' : 'Watch (40-59%)', s: 20 };
    return { label: lang === 'ar' ? 'يحتاج تدخل (<40%)' : 'Action Needed (<40%)', s: 21 };
  }

  function exportFormattedWorkbook(options) {
    // options: { filename, sheets: [{ name, cols, rows, merges, autoFilter, freezeRow, rtl }] }
    const sheets = options.sheets;
    const entries = [];

    // [Content_Types].xml
    let ctOverrides = '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>' +
                      '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>';
    let wbSheetsXml = '';
    let wbRelsXml = '';

    for (let i = 0; i < sheets.length; i++) {
      const idx = i + 1;
      const safeName = String(sheets[i].name).replace(/[\\/?*\[\]:]/g, '').slice(0, 31);
      ctOverrides += `<Override PartName="/xl/worksheets/sheet${idx}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`;
      wbSheetsXml += `<sheet name="${escXml(safeName)}" sheetId="${idx}" r:id="rId${idx}"/>`;
      wbRelsXml += `<Relationship Id="rId${idx}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet${idx}.xml"/>`;
      entries.push({
        name: `xl/worksheets/sheet${idx}.xml`,
        data: textEncoder.encode(buildSheetXml(sheets[i]))
      });
    }

    const stylesRelId = `rId${sheets.length + 1}`;
    wbRelsXml += `<Relationship Id="${stylesRelId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>`;

    entries.unshift(
      {
        name: '[Content_Types].xml',
        data: textEncoder.encode(
          '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
          '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
          '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
          '<Default Extension="xml" ContentType="application/xml"/>' +
          ctOverrides + '</Types>'
        )
      },
      {
        name: '_rels/.rels',
        data: textEncoder.encode(
          '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
          '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
          '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>' +
          '</Relationships>'
        )
      },
      {
        name: 'xl/workbook.xml',
        data: textEncoder.encode(
          '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
          '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
          `<sheets>${wbSheetsXml}</sheets></workbook>`
        )
      },
      {
        name: 'xl/_rels/workbook.xml.rels',
        data: textEncoder.encode(
          '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
          `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${wbRelsXml}</Relationships>`
        )
      },
      {
        name: 'xl/styles.xml',
        data: textEncoder.encode(STYLES_XML)
      }
    );

    const zipBytes = buildZip(entries);
    const blob = new Blob([zipBytes], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = options.filename || 'Edita_Adhoc_Report_2026.xlsx';
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
    setTimeout(() => URL.revokeObjectURL(url), 1500);
    return zipBytes.length;
  }

  global.EDITA_XLSX = {
    exportFormattedWorkbook,
    tierPctStyle,
    tierStatus
  };
})(window);
