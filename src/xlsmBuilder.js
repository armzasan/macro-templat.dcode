import JSZip from 'jszip';
import { DEFAULT_GIN_COLUMNS } from './templateConfig.js';

function buildButtonsVml(buttons) {
  const shapes = buttons
    .map(
      (b, idx) => ` <v:shape id="_x0000_s${1025 + idx}" type="#_x0000_t201" style="position:absolute;margin-left:0;margin-top:0;width:115pt;height:28pt;z-index:${idx + 1}" o:button="t" fillcolor="buttonFace [67]" strokecolor="windowText [64]" o:insetmode="auto">
  <v:fill color2="buttonFace [67]" o:detectmouseclick="t"/>
  <o:lock v:ext="edit" rotation="t"/>
  <v:textbox style="mso-direction-alt:auto" o:singleclick="f">
   <div style="text-align:center"><font face="Tahoma" size="200" color="#000000"><b>${b.caption}</b></font></div>
  </v:textbox>
  <x:ClientData ObjectType="Button">
   <x:Anchor>${b.c1}, 4, ${b.r1}, 2, ${b.c2}, 0, ${b.r2}, 16</x:Anchor>
   <x:PrintObject>False</x:PrintObject>
   <x:AutoFill>False</x:AutoFill>
   <x:FmlaMacro>${b.macro}</x:FmlaMacro>
   <x:TextHAlign>Center</x:TextHAlign>
   <x:TextVAlign>Center</x:TextVAlign>
  </x:ClientData>
 </v:shape>`,
    )
    .join('\n');

  return `<xml xmlns:v="urn:schemas-microsoft-com:vml"
 xmlns:o="urn:schemas-microsoft-com:office:office"
 xmlns:x="urn:schemas-microsoft-com:office:excel">
 <o:shapelayout v:ext="edit">
  <o:idmap v:ext="edit" data="1"/>
 </o:shapelayout>
 <v:shapetype id="_x0000_t201" coordsize="21600,21600" o:spt="201" path="m,l,21600r21600,l21600,xe">
  <v:stroke joinstyle="miter"/>
  <v:path shadowok="f" o:extrusionok="f" strokeok="f" fillok="f" o:connecttype="rect"/>
  <o:lock v:ext="edit" shapetype="t"/>
 </v:shapetype>
${shapes}
</xml>`;
}

export async function packageAsXlsm(
  xlsxBuffer,
  vbaProjectBuffer,
  { panaSheetIndex = 2, sheetIndex = null, buttonColNum = 14, buttons = null } = {},
) {
  const zip = await JSZip.loadAsync(xlsxBuffer);
  const targetSheetIndex = sheetIndex ?? panaSheetIndex;
  const col0 = Math.max(0, buttonColNum - 1);
  const buttonDefs = buttons || [
    { caption: 'พิมพ์ฟอร์ม (A4)', macro: 'PrintPana', c1: col0, r1: 4, c2: col0 + 2, r2: 5 },
    { caption: 'ล้างยอดกรอกมือ', macro: 'ClearPayments', c1: col0, r1: 6, c2: col0 + 2, r2: 7 },
  ];

  // 1. Inject compiled vbaProject.bin
  zip.file('xl/vbaProject.bin', vbaProjectBuffer);

  // 2. Update [Content_Types].xml for .xlsm + vbaProject.bin + VML buttons
  let contentTypes = await zip.file('[Content_Types].xml').async('string');
  contentTypes = contentTypes.replace(
    'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml',
    'application/vnd.ms-excel.sheet.macroEnabled.main+xml',
  );
  if (!contentTypes.includes('Extension="vml"')) {
    contentTypes = contentTypes.replace(
      '<Types ',
      '<Types ',
    ).replace(
      '</Types>',
      '<Default Extension="vml" ContentType="application/vnd.openxmlformats-officedocument.vmlDrawing"/></Types>',
    );
  }
  if (!contentTypes.includes('/xl/vbaProject.bin')) {
    contentTypes = contentTypes.replace(
      '</Types>',
      '<Override PartName="/xl/vbaProject.bin" ContentType="application/vnd.ms-office.vbaProject"/></Types>',
    );
  }
  zip.file('[Content_Types].xml', contentTypes);

  // 3. Link vbaProject.bin in xl/_rels/workbook.xml.rels
  let wbRels = await zip.file('xl/_rels/workbook.xml.rels').async('string');
  if (!wbRels.includes('vbaProject.bin')) {
    wbRels = wbRels.replace(
      '</Relationships>',
      '<Relationship Id="rIdVbaProject" Type="http://schemas.microsoft.com/office/2006/relationships/vbaProject" Target="vbaProject.bin"/></Relationships>',
    );
    zip.file('xl/_rels/workbook.xml.rels', wbRels);
  }

  // 4. Add Form Control buttons VML to target worksheet
  const sheetPath = `xl/worksheets/sheet${targetSheetIndex}.xml`;
  const sheetRelsPath = `xl/worksheets/_rels/sheet${targetSheetIndex}.xml.rels`;
  const sheetFile = zip.file(sheetPath);
  if (sheetFile) {
    zip.file('xl/drawings/vmlDrawing1.vml', buildButtonsVml(buttonDefs));

    let sheetXml = await sheetFile.async('string');
    if (!sheetXml.includes('xmlns:r=')) {
      sheetXml = sheetXml.replace(
        '<worksheet ',
        '<worksheet xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" ',
      );
    }
    if (!sheetXml.includes('<legacyDrawing ')) {
      sheetXml = sheetXml.replace('</worksheet>', '<legacyDrawing r:id="rIdVml1"/></worksheet>');
    }
    zip.file(sheetPath, sheetXml);

    const relEntry = '<Relationship Id="rIdVml1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/vmlDrawing" Target="../drawings/vmlDrawing1.vml"/>';
    const existingRels = zip.file(sheetRelsPath);
    if (existingRels) {
      let relsXml = await existingRels.async('string');
      if (!relsXml.includes('vmlDrawing1.vml')) {
        relsXml = relsXml.replace('</Relationships>', `${relEntry}</Relationships>`);
        zip.file(sheetRelsPath, relsXml);
      }
    } else {
      zip.file(
        sheetRelsPath,
        `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${relEntry}</Relationships>`,
      );
    }
  }

  return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
}

function escapeXml(val) {
  return String(val ?? '')
    .replaceAll('&', '&amp;')
    .replaceAll('<', '&lt;')
    .replaceAll('>', '&gt;')
    .replaceAll('"', '&quot;');
}

export async function customizeOriginalGinXlsm(
  templateBuffer,
  config,
  adminProductMaster = [],
  vbaGinBuffer = null,
  seqRows = null,
  ginFormulas = null,
) {
  const zip = await JSZip.loadAsync(templateBuffer);
  if (vbaGinBuffer) {
    zip.file('xl/vbaProject.bin', vbaGinBuffer);
  }
  const pmEndRow = Math.max(150, (adminProductMaster?.length || 0) + 1);
  const sheet2 = zip.file('xl/worksheets/sheet2.xml');
  if (sheet2) {
    let xml = await sheet2.async('string');
    const colLetters = ['A','B','C','D','E','F','G','H','I','J','K','L','M','N','O','P','Q','R','S'];

    // 1. Update column widths & hidden state for A..S (cols 1..19), keep cols 20..22 intact
    const colEls = config.columns.slice(0, 19).map((c, idx) => {
      const colNum = idx + 1;
      const w = Number(c.width) || 12;
      const hiddenAttr = c.enabled ? '' : ' hidden="1"';
      return `<col min="${colNum}" max="${colNum}" width="${w}" customWidth="1"${hiddenAttr}/>`;
    });
    colEls.push(
      '<col min="20" max="20" width="6.83203125" customWidth="1"/>',
      '<col min="21" max="21" width="9.6640625" customWidth="1"/>',
      '<col min="22" max="22" width="3.33203125" customWidth="1"/>',
    );
    xml = xml.replace(/<cols>[\s\S]*?<\/cols>/, `<cols>${colEls.join('')}</cols>`);

    // 2. Remap cells in Row 4 (headers) & Row 5+ (data/formulas) according to user's column order
    const origLettersById = Object.fromEntries(DEFAULT_GIN_COLUMNS.map((c, i) => [c.id, colLetters[i]]));
    const newLetterById = Object.fromEntries(config.columns.slice(0, 19).map((c, i) => [c.id, colLetters[i]]));
    const oldToNew = {};
    config.columns.slice(0, 19).forEach((c, newIdx) => {
      const origL = origLettersById[c.id];
      if (origL) oldToNew[origL] = colLetters[newIdx];
    });

    const r4Match = xml.match(/<row r="4"[^>]*>[\s\S]*?<\/row>/);
    if (r4Match) {
      const r4 = r4Match[0];
      const origCellStyles = {};
      for (const l of colLetters) {
        const m = r4.match(new RegExp(`<c r="${l}4"([^>]*)>`));
        const sm = m?.[1]?.match(/s="[^"]+"/);
        origCellStyles[l] = sm ? ` ${sm[0]}` : '';
      }
      const rebuiltAtoS = config.columns
        .slice(0, 19)
        .map((c, newIdx) => {
          const newAddr = `${colLetters[newIdx]}4`;
          const styleAttr = origCellStyles[origLettersById[c.id]] || origCellStyles[colLetters[newIdx]] || '';
          return `<c r="${newAddr}"${styleAttr} t="inlineStr"><is><t>${escapeXml(c.label)}</t></is></c>`;
        })
        .join('');
      const openTag = r4.match(/^<row r="4"[^>]*>/)[0];
      const tailCells = [...r4.matchAll(/<c r="(?:[T-Z]|AA)4"(?:[^>]*\/>|[^>]*>[\s\S]*?<\/c>)/g)]
        .map((m) => m[0])
        .join('');
      xml = xml.replace(r4, `${openTag}${rebuiltAtoS}${tailCells}</row>`);
    }

    // Rewrite formula references in sheet2.xml for moved SKU / pick totals columns
    const newSku = newLetterById.sku || 'E';
    const newCase = newLetterById.pickCase || 'K';
    const newPack = newLetterById.pickPack || 'L';
    const newPiece = newLetterById.pickPiece || 'M';
    if (newSku !== 'E') {
      xml = xml.replaceAll('$E$5:$E$604', `$${newSku}$5:$${newSku}$604`);
    }
    if (newCase !== 'K') xml = xml.replaceAll('SUM(K:K)', `SUM(${newCase}:${newCase})`);
    if (newPack !== 'L') xml = xml.replaceAll('SUM(L:L)', `SUM(${newPack}:${newPack})`);
    if (newPiece !== 'M') xml = xml.replaceAll('SUM(M:M)', `SUM(${newPiece}:${newPiece})`);

    // Remap Row 5+ cells A..S when order changed
    const orderChanged = config.columns.slice(0, 19).some((c, i) => origLettersById[c.id] !== colLetters[i]);
    if (orderChanged) {
      xml = xml.replace(/<row r="([5-9]|[1-9]\d+)"[^>]*>[\s\S]*?<\/row>/g, (rowXml, rowNum) => {
        const openTag = rowXml.match(/^<row [^>]*>/)[0];
        const cellMatches = [...rowXml.matchAll(/<c r="([A-Z]+)(\d+)"(?:[^>]*\/>|[^>]*>[\s\S]*?<\/c>)/g)];
        const mapped = [];
        for (const m of cellMatches) {
          const [full, colL, rN] = m;
          const targetCol = oldToNew[colL];
          if (targetCol) {
            mapped.push({
              idx: colLetters.indexOf(targetCol),
              xml: full.replace(`r="${colL}${rN}"`, `r="${targetCol}${rN}"`),
            });
          } else {
            mapped.push({ idx: 999, xml: full });
          }
        }
        mapped.sort((a, b) => a.idx - b.idx);
        return `${openTag}${mapped.map((x) => x.xml).join('')}</row>`;
      });
    }

    // 3. Expand Product master lookup range in macro formulas if uploaded list exceeds 149 rows
    if (pmEndRow > 150) {
      xml = xml.replace(/('Product master'!\$[A-C]\$2:\$[A-C]\$)150\b/g, `$1${pmEndRow}`);
    }

    // 3b. Apply Admin formula overrides for GIN dynamic array columns (Q=BU, R=Category, S=Brand)
    if (ginFormulas && typeof ginFormulas === 'object') {
      for (const colKey of ['Q', 'R', 'S']) {
        const rawF = (ginFormulas[colKey] || '').trim().replace(/^=/, '');
        if (!rawF) continue;
        const re = new RegExp(`(<f\\b[^>]*\\bref="${colKey}5:${colKey}604"[^>]*>)[\\s\\S]*?(</f>)`);
        xml = xml.replace(re, `$1${escapeXml(rawF)}$2`);
      }
    }

    // 4. Write MacroConfig (auto) into col AB (rows 1..9) so dynamic VBA follows reordered columns
    const printableNewIdx = config.columns
      .slice(0, 19)
      .map((c, i) => (c.enabled && c.printable ? i : -1))
      .filter((i) => i >= 0);
    const lastPrintCol = colLetters[printableNewIdx.length ? printableNewIdx[printableNewIdx.length - 1] : 12];
    const orient = config.orientation === 'portrait' ? 'portrait' : 'landscape';
    const cfgVals = [
      'MacroConfig (auto)',
      newSku,
      newLetterById.seq || 'A',
      newLetterById.desc || 'C',
      newLetterById.bu || 'Q',
      newLetterById.category || 'R',
      newLetterById.brand || 'S',
      lastPrintCol,
      orient,
      newLetterById.reason || 'P',
      newCase,
      newPack,
      newPiece,
    ];
    cfgVals.forEach((val, idx) => {
      const rNum = idx + 1;
      const cellXml = `<c r="AB${rNum}" t="inlineStr"><is><t>${escapeXml(val)}</t></is></c>`;
      const rowRe = new RegExp(`(<row r="${rNum}"[^>]*>)([\\s\\S]*?)(</row>)`);
      if (rowRe.test(xml)) {
        xml = xml.replace(rowRe, `$1$2${cellXml}$3`);
      } else {
        xml = xml.replace('</sheetData>', `<row r="${rNum}">${cellXml}</row></sheetData>`);
      }
    });

    // 5. Update pageSetup orientation if present
    xml = xml.replace(/(<pageSetup[^>]*\borientation=")[^"]*(")/, `$1${orient}$2`);

    zip.file('xl/worksheets/sheet2.xml', xml);
  }

  // 5. Patch Product master (sheet4.xml) if Admin uploaded updated rows
  if (adminProductMaster?.length) {
    const sheet4 = zip.file('xl/worksheets/sheet4.xml');
    if (sheet4) {
      let xml4 = await sheet4.async('string');
      const allRows = [['BU', 'Category Description', 'Brand Description'], ...adminProductMaster];
      const cols = ['A', 'B', 'C'];
      const sheetData = allRows
        .map((r, idx) => {
          const rowNum = idx + 1;
          const cells = cols
            .map((c, ci) => `<c r="${c}${rowNum}" t="inlineStr"><is><t>${escapeXml(r[ci] ?? '')}</t></is></c>`)
            .join('');
          return `<row r="${rowNum}">${cells}</row>`;
        })
        .join('');
      xml4 = xml4.replace(/<sheetData>[\s\S]*?<\/sheetData>/, `<sheetData>${sheetData}</sheetData>`);
      xml4 = xml4.replace(/<dimension ref="[^"]*"\/>/, `<dimension ref="A1:C${allRows.length}"/>`);
      zip.file('xl/worksheets/sheet4.xml', xml4);
    }
  }

  // 6. Patch Product Sequence HPC (sheet3.xml) from the shared Product Sequence HPC.xlsx
  if (seqRows?.length) {
    const sheet3 = zip.file('xl/worksheets/sheet3.xml');
    if (sheet3) {
      let xml3 = await sheet3.async('string');
      const cols = ['A', 'B', 'C', 'D', 'E', 'F'];
      const rowXmls = [];
      for (let i = 0; i < seqRows.length; i++) {
        const r = seqRows[i];
        const rowNum = i + 1;
        let cells = '';
        for (let ci = 0; ci < cols.length; ci++) {
          const val = r[ci];
          if (val === '' || val === null || val === undefined) continue;
          if (typeof val === 'number' && Number.isFinite(val)) {
            cells += `<c r="${cols[ci]}${rowNum}"><v>${val}</v></c>`;
          } else {
            cells += `<c r="${cols[ci]}${rowNum}" t="inlineStr"><is><t>${escapeXml(val)}</t></is></c>`;
          }
        }
        rowXmls.push(`<row r="${rowNum}">${cells}</row>`);
      }
      xml3 = xml3.replace(/<sheetData>[\s\S]*?<\/sheetData>/, `<sheetData>${rowXmls.join('')}</sheetData>`);
      xml3 = xml3.replace(/<dimension ref="[^"]*"\/>/, `<dimension ref="A1:F${seqRows.length}"/>`);
      zip.file('xl/worksheets/sheet3.xml', xml3);
    }
  }

  // 7. Upgrade pana sheet (sheet7.xml) outlet lookup from 4000 rows to full column so credit stores past row 4000 are never missed
  const sheet7 = zip.file('xl/worksheets/sheet7.xml');
  if (sheet7) {
    let xml7 = await sheet7.async('string');
    xml7 = xml7
      .replaceAll('outlet!$F$2:$F$4000', 'outlet!$F:$F')
      .replaceAll('outlet!$T$2:$T$4000', 'outlet!$T:$T')
      .replaceAll('outlet!$U$2:$U$4000', 'outlet!$U:$U');
    zip.file('xl/worksheets/sheet7.xml', xml7);
  }

  return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
}

export async function customizeStockTemplateXlsx(templateBuffer, config) {
  const zip = await JSZip.loadAsync(templateBuffer);
  const sheet1 = zip.file('xl/worksheets/sheet1.xml');
  if (sheet1) {
    let xml = await sheet1.async('string');
    // Write 19-row user column layout into Z1:AD19 so Macro Stock reads it before BuildHeaders clears Sheet1
    // Z=marker/origCol, AA=enabled(1/0), AB=width, AC=customLabel
    const layoutRows = config.columns.slice(0, 19);
    const appendCells = (rowNum, cellsXml) => {
      const rowRe = new RegExp(`(<row r="${rowNum}"[^>]*>)([\\s\\S]*?)(</row>)`);
      if (rowRe.test(xml)) {
        xml = xml.replace(rowRe, `$1$2${cellsXml}$3`);
      } else {
        xml = xml.replace('</sheetData>', `<row r="${rowNum}">${cellsXml}</row></sheetData>`);
      }
    };

    // Row 1 marker in Z1 + rows 2..20 hold the 19 column specs in Z..AC
    appendCells(1, '<c r="Z1" t="inlineStr"><is><t>StockLayout (auto)</t></is></c>');
    layoutRows.forEach((c, idx) => {
      const rNum = idx + 2;
      const cellsXml =
        `<c r="Z${rNum}"><v>${Number(c.origCol) || idx + 1}</v></c>` +
        `<c r="AA${rNum}"><v>${c.enabled ? 1 : 0}</v></c>` +
        `<c r="AB${rNum}"><v>${Number(c.width) || 12}</v></c>` +
        `<c r="AC${rNum}" t="inlineStr"><is><t>${escapeXml(c.label)}</t></is></c>`;
      appendCells(rNum, cellsXml);
    });

    zip.file('xl/worksheets/sheet1.xml', xml);
  }
  return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
}
