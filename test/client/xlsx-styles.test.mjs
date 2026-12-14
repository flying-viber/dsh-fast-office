// SPDX-License-Identifier: AGPL-3.0-only
// dsh-fast-office — see LICENSE and THIRD_PARTY_NOTICES.md.

import { describe, it } from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import JSZip from 'jszip';
import {
  extractXlsxStyles,
  resolveSheetCellStyle,
  resolveSheetJsFallbackStyle,
} from '../../src/client/xlsx-styles.js';

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const FIXTURE_XLSX = path.resolve(__dirname, '../../fixtures/office-demo.xlsx');

async function buildStyledXlsxBuffer() {
  const zip = new JSZip();

  zip.file(
    'xl/workbook.xml',
    `<?xml version="1.0" encoding="UTF-8"?>
    <workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
              xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
      <sheets>
        <sheet name="StyledSheet" sheetId="1" r:id="rId1"/>
      </sheets>
    </workbook>`,
  );

  zip.file(
    'xl/_rels/workbook.xml.rels',
    `<?xml version="1.0" encoding="UTF-8"?>
    <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
      <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
    </Relationships>`,
  );

  zip.file(
    'xl/theme/theme1.xml',
    `<?xml version="1.0" encoding="UTF-8"?>
    <a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
      <a:themeElements>
        <a:clrScheme name="Office">
          <a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1>
          <a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1>
          <a:dk2><a:srgbClr val="44546A"/></a:dk2>
          <a:lt2><a:srgbClr val="E7E6E6"/></a:lt2>
          <a:accent1><a:srgbClr val="4472C4"/></a:accent1>
          <a:accent2><a:srgbClr val="ED7D31"/></a:accent2>
        </a:clrScheme>
      </a:themeElements>
    </a:theme>`,
  );

  zip.file(
    'xl/styles.xml',
    `<?xml version="1.0" encoding="UTF-8"?>
    <styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
      <fonts count="5">
        <font><sz val="11"/><color theme="1"/><name val="Calibri"/></font>
        <font><b/><sz val="11"/><color rgb="FFFF0000"/><name val="Calibri"/></font>
        <font><i/><u/><strike/><sz val="16"/><color indexed="4"/><name val="Calibri"/></font>
        <font><b/><sz val="11"/><color theme="0"/><name val="Calibri"/></font>
        <font><sz val="11"/><color theme="1"/></font>
      </fonts>
      <fills count="4">
        <fill><patternFill patternType="none"/></fill>
        <fill><patternFill patternType="gray125"/></fill>
        <fill><patternFill patternType="solid"><fgColor rgb="FFFFFF00"/><bgColor indexed="64"/></patternFill></fill>
        <fill><patternFill patternType="solid"><fgColor theme="4" tint="-0.25"/></patternFill></fill>
      </fills>
      <borders count="2">
        <border><left/><right/><top/><bottom/></border>
        <border>
          <top style="medium"><color rgb="FF336699"/></top>
          <bottom style="thin"><color auto="1"/></bottom>
        </border>
      </borders>
      <cellXfs count="6">
        <xf fontId="0" fillId="0" borderId="0"/>
        <xf fontId="0" fillId="2" borderId="0"/>
        <xf fontId="1" fillId="0" borderId="0"/>
        <xf fontId="2" fillId="0" borderId="1"><alignment horizontal="center" vertical="top"/></xf>
        <xf fontId="3" fillId="3" borderId="0"/>
        <xf fontId="1" fillId="2" borderId="0"/>
      </cellXfs>
    </styleSheet>`,
  );

  zip.file(
    'xl/sharedStrings.xml',
    `<?xml version="1.0" encoding="UTF-8"?>
    <sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="2" uniqueCount="2">
      <si><t>Plain text</t></si>
      <si>
        <r><t>Normal </t></r>
        <r><rPr><b/><color rgb="FFFF0000"/></rPr><t>BoldRed</t></r>
      </si>
    </sst>`,
  );

  zip.file(
    'xl/worksheets/sheet1.xml',
    `<?xml version="1.0" encoding="UTF-8"?>
    <worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
      <cols>
        <col min="4" max="4" style="2"/>
      </cols>
      <sheetData>
        <row r="1">
          <c r="A1" s="1" t="s"><v>0</v></c>
          <c r="B1" s="2" t="s"><v>0</v></c>
          <c r="C1" s="3" t="s"><v>0</v></c>
          <c r="D1" t="s"><v>0</v></c>
        </row>
        <row r="2" s="1" customFormat="1">
          <c r="A2" t="s"><v>1</v></c>
          <c r="B2" s="4" t="s"><v>0</v></c>
          <c r="C2" s="5"/>
          <c r="E2" t="inlineStr"><is><r><rPr><i/><color rgb="FF00AA00"/></rPr><t>Inline</t></r></is></c>
        </row>
      </sheetData>
    </worksheet>`,
  );

  return zip.generateAsync({ type: 'uint8array' });
}

describe('xlsx-styles', () => {
  it('extracts yellow fill, red bold text, borders, alignment, theme+tint, and row/col defaults', async () => {
    const buf = await buildStyledXlsxBuffer();
    const stylesBySheet = await extractXlsxStyles(buf);
    assert.ok(stylesBySheet instanceof Map);

    const sheet = stylesBySheet.get('StyledSheet');
    assert.ok(sheet);

    // A1: yellow background + automatic dark text for dark-mode readability
    const a1 = resolveSheetCellStyle(sheet, 0, 0, 'A1');
    assert.equal(a1.backgroundColor, '#FFFF00');
    assert.equal(a1.color, '#111111');

    // B1: bold red text, no background
    const b1 = resolveSheetCellStyle(sheet, 0, 1, 'B1');
    assert.equal(b1.fontWeight, 700);
    assert.equal(b1.color, '#FF0000');
    assert.equal(b1.backgroundColor, undefined);

    // C1: italic + underline + strike + 16pt + indexed blue + borders + alignment
    const c1 = resolveSheetCellStyle(sheet, 0, 2, 'C1');
    assert.equal(c1.fontStyle, 'italic');
    assert.equal(c1.textDecoration, 'underline line-through');
    assert.equal(c1.color, '#0000FF');
    assert.equal(c1.fontSize, '19px');
    assert.equal(c1.textAlign, 'center');
    assert.equal(c1.verticalAlign, 'top');
    assert.equal(c1.borderTop, '2px solid #336699');
    assert.ok(c1.borderBottom.startsWith('1px solid '));

    // D1: inherits column default style (bold red)
    const d1 = resolveSheetCellStyle(sheet, 0, 3, 'D1');
    assert.equal(d1.fontWeight, 700);
    assert.equal(d1.color, '#FF0000');

    // A2: inherits row customFormat style (yellow fill) + has rich-text shared string runs
    const a2 = resolveSheetCellStyle(sheet, 1, 0, 'A2');
    assert.equal(a2.backgroundColor, '#FFFF00');
    const a2Runs = sheet.cellRichRuns.get('A2');
    assert.equal(a2Runs.length, 2);
    assert.equal(a2Runs[0].text, 'Normal ');
    assert.equal(a2Runs[0].style, null);
    assert.equal(a2Runs[1].text, 'BoldRed');
    assert.equal(a2Runs[1].style.fontWeight, 700);
    assert.equal(a2Runs[1].style.color, '#FF0000');

    // B2: darkened theme accent1 fill + white bold text (theme 0 = lt1 = #FFFFFF)
    const b2 = resolveSheetCellStyle(sheet, 1, 1, 'B2');
    assert.equal(b2.fontWeight, 700);
    assert.equal(b2.color, '#FFFFFF');
    assert.ok(/^#[0-9A-F]{6}$/.test(b2.backgroundColor));
    assert.notEqual(b2.backgroundColor, '#4472C4');

    // C2: empty styled cell (yellow fill + bold red)
    const c2 = resolveSheetCellStyle(sheet, 1, 2, 'C2');
    assert.equal(c2.backgroundColor, '#FFFF00');
    assert.equal(c2.color, '#FF0000');
    assert.equal(c2.fontWeight, 700);

    // E2: inlineStr rich text runs
    const e2Runs = sheet.cellRichRuns.get('E2');
    assert.equal(e2Runs.length, 1);
    assert.equal(e2Runs[0].text, 'Inline');
    assert.equal(e2Runs[0].style.fontStyle, 'italic');
    assert.equal(e2Runs[0].style.color, '#00AA00');
  });

  it('returns null for non-OOXML bytes (e.g. CSV) and supports SheetJS fallback', async () => {
    const csv = new TextEncoder().encode('a,b,c\n1,2,3\n');
    assert.equal(await extractXlsxStyles(csv), null);

    const fallback = resolveSheetJsFallbackStyle({
      s: { patternType: 'solid', fgColor: { rgb: 'FFFF00' } },
    });
    assert.deepEqual(fallback, { backgroundColor: '#FFFF00', color: '#111111' });
  });

  it('parses fixture office-demo.xlsx without errors', async () => {
    const bytes = new Uint8Array(fs.readFileSync(FIXTURE_XLSX));
    const stylesBySheet = await extractXlsxStyles(bytes);
    assert.ok(stylesBySheet instanceof Map);
    assert.ok(stylesBySheet.has('报价单'));
  });
});
