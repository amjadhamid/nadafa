/* Pure-JS Offline XLSX / CSV / JSON Export & Import Module */
(function (global) {
  'use strict';

  const CRC_TABLE = new Uint32Array(256);
  for (let i = 0; i < 256; i++) {
    let c = i;
    for (let j = 0; j < 8; j++) {
      c = (c & 1) ? (0xedb88320 ^ (c >>> 1)) : (c >>> 1);
    }
    CRC_TABLE[i] = c >>> 0;
  }

  function crc32(bytes) {
    let crc = 0xffffffff;
    for (let i = 0; i < bytes.length; i++) {
      crc = CRC_TABLE[(crc ^ bytes[i]) & 0xff] ^ (crc >>> 8);
    }
    return (crc ^ 0xffffffff) >>> 0;
  }

  function utf8(str) {
    return new TextEncoder().encode(str);
  }

  function u16(v) {
    return [v & 0xff, (v >>> 8) & 0xff];
  }

  function u32(v) {
    return [v & 0xff, (v >>> 8) & 0xff, (v >>> 16) & 0xff, (v >>> 24) & 0xff];
  }

  function buildStoredZip(files) {
    const localChunks = [];
    const centralChunks = [];
    let offset = 0;

    for (const f of files) {
      const nameBytes = utf8(f.name);
      const data = f.bytes;
      const crc = crc32(data);
      const size = data.length;

      const localHeader = new Uint8Array([
        0x50, 0x4b, 0x03, 0x04,
        ...u16(20), ...u16(0x0800), ...u16(0),
        ...u16(0), ...u16(0x5521),
        ...u32(crc), ...u32(size), ...u32(size),
        ...u16(nameBytes.length), ...u16(0)
      ]);
      localChunks.push(localHeader, nameBytes, data);

      const centralHeader = new Uint8Array([
        0x50, 0x4b, 0x01, 0x02,
        ...u16(20), ...u16(20), ...u16(0x0800), ...u16(0),
        ...u16(0), ...u16(0x5521),
        ...u32(crc), ...u32(size), ...u32(size),
        ...u16(nameBytes.length), ...u16(0), ...u16(0),
        ...u16(0), ...u16(0), ...u32(0), ...u32(offset)
      ]);
      centralChunks.push(centralHeader, nameBytes);
      offset += localHeader.length + nameBytes.length + size;
    }

    let cdSize = 0;
    for (const c of centralChunks) cdSize += c.length;

    const eocd = new Uint8Array([
      0x50, 0x4b, 0x05, 0x06,
      ...u16(0), ...u16(0),
      ...u16(files.length), ...u16(files.length),
      ...u32(cdSize), ...u32(offset), ...u16(0)
    ]);

    const total = offset + cdSize + eocd.length;
    const out = new Uint8Array(total);
    let pos = 0;
    for (const c of localChunks) { out.set(c, pos); pos += c.length; }
    for (const c of centralChunks) { out.set(c, pos); pos += c.length; }
    out.set(eocd, pos);
    return out;
  }

  function xmlEsc(val) {
    return String(val == null ? '' : val)
      .replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g, '')
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;');
  }

  function colName(idx) {
    let s = '';
    let n = idx + 1;
    while (n > 0) {
      const rem = (n - 1) % 26;
      s = String.fromCharCode(65 + rem) + s;
      n = Math.floor((n - 1) / 26);
    }
    return s;
  }

  function buildWorksheetXml(headers, dataRows, opts) {
    const rtl = opts && opts.rtl !== false ? ' rightToLeft="1"' : '';
    const lastCol = colName(Math.max(0, headers.length - 1));
    const totalRows = dataRows.length + 1;
    const parts = [
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
      '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">',
      `<sheetViews><sheetView workbookViewId="0"${rtl}>`,
      '<pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/>',
      '</sheetView></sheetViews>',
      '<sheetFormatPr defaultRowHeight="20"/>',
      '<sheetData>'
    ];

    parts.push('<row r="1" ht="28" customHeight="1">');
    for (let c = 0; c < headers.length; c++) {
      const st = (opts && opts.headerStyleFn) ? opts.headerStyleFn(c) : 1;
      parts.push(`<c r="${colName(c)}1" t="inlineStr" s="${st}"><is><t>${xmlEsc(headers[c])}</t></is></c>`);
    }
    parts.push('</row>');

    for (let r = 0; r < dataRows.length; r++) {
      const rowNum = r + 2;
      const rowObj = dataRows[r];
      const vals = Array.isArray(rowObj) ? rowObj : rowObj.values;
      const rowStyle = (!Array.isArray(rowObj) && rowObj.style) ? rowObj.style : 0;
      parts.push(`<row r="${rowNum}">`);
      for (let c = 0; c < headers.length; c++) {
        const val = vals[c] == null ? '' : String(vals[c]);
        const st = (opts && opts.cellStyleFn) ? opts.cellStyleFn(r, c, rowObj) : rowStyle;
        if (val === '' && st === 0) continue;
        parts.push(`<c r="${colName(c)}${rowNum}" t="inlineStr" s="${st}"><is><t xml:space="preserve">${xmlEsc(val)}</t></is></c>`);
      }
      parts.push('</row>');
    }

    parts.push('</sheetData>');
    parts.push(`<autoFilter ref="A1:${lastCol}${Math.max(1, totalRows)}"/>`);
    parts.push('</worksheet>');
    return parts.join('');
  }

  function buildStylesXml() {
    return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <fonts count="3">
    <font><sz val="10"/><name val="Arial"/><color rgb="FF0F172A"/></font>
    <font><b/><sz val="10"/><name val="Arial"/><color rgb="FFFFFFFF"/></font>
    <font><sz val="10"/><name val="Arial"/><color rgb="FF7F1D1D"/></font>
  </fonts>
  <fills count="6">
    <fill><patternFill patternType="none"/></fill>
    <fill><patternFill patternType="gray125"/></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FF16324F"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FF0F766E"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFFEE2E2"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFF0FDFA"/></patternFill></fill>
  </fills>
  <borders count="2">
    <border><left/><right/><top/><bottom/><diagonal/></border>
    <border>
      <left style="thin"><color rgb="FFE2E8F0"/></left>
      <right style="thin"><color rgb="FFE2E8F0"/></right>
      <top style="thin"><color rgb="FFE2E8F0"/></top>
      <bottom style="thin"><color rgb="FFE2E8F0"/></bottom>
      <diagonal/>
    </border>
  </borders>
  <cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
  <cellXfs count="5">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="center"/></xf>
    <xf numFmtId="0" fontId="1" fillId="2" borderId="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>
    <xf numFmtId="0" fontId="1" fillId="3" borderId="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>
    <xf numFmtId="0" fontId="2" fillId="4" borderId="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="center"/></xf>
    <xf numFmtId="0" fontId="0" fillId="5" borderId="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="center"/></xf>
  </cellXfs>
</styleSheet>`;
  }

  function triggerDownload(blob, filename) {
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = filename;
    document.body.appendChild(a);
    a.click();
    setTimeout(() => {
      document.body.removeChild(a);
      URL.revokeObjectURL(url);
    }, 300);
  }

  function exportXlsx(sheets, filename) {
    const files = [];
    const contentOverrides = [];
    const wbSheets = [];
    const wbRels = [];

    sheets.forEach((sh, i) => {
      const idx = i + 1;
      const sheetName = String(sh.name || `Sheet${idx}`).slice(0, 31).replace(/[\\/?*\[\]:]/g, ' ');
      const xml = buildWorksheetXml(sh.headers, sh.rows, sh.opts);
      files.push({ name: `xl/worksheets/sheet${idx}.xml`, bytes: utf8(xml) });
      contentOverrides.push(`<Override PartName="/xl/worksheets/sheet${idx}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`);
      wbSheets.push(`<sheet name="${xmlEsc(sheetName)}" sheetId="${idx}" r:id="rId${idx}"/>`);
      wbRels.push(`<Relationship Id="rId${idx}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet${idx}.xml"/>`);
    });

    const stylesId = sheets.length + 1;
    wbRels.push(`<Relationship Id="rId${stylesId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>`);

    const contentTypes = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
  ${contentOverrides.join('')}
</Types>`;

    const rootRels = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>`;

    const workbookXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets>${wbSheets.join('')}</sheets>
</workbook>`;

    const workbookRels = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  ${wbRels.join('')}
</Relationships>`;

    files.unshift(
      { name: '[Content_Types].xml', bytes: utf8(contentTypes) },
      { name: '_rels/.rels', bytes: utf8(rootRels) },
      { name: 'xl/workbook.xml', bytes: utf8(workbookXml) },
      { name: 'xl/_rels/workbook.xml.rels', bytes: utf8(workbookRels) },
      { name: 'xl/styles.xml', bytes: utf8(buildStylesXml()) }
    );

    const zipBytes = buildStoredZip(files);
    const blob = new Blob([zipBytes], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
    triggerDownload(blob, filename.endsWith('.xlsx') ? filename : filename + '.xlsx');
  }

  function exportCsv(headers, rows, filename) {
    const esc = (v) => {
      const s = String(v == null ? '' : v);
      if (/[",\r\n]/.test(s)) return '"' + s.replace(/"/g, '""') + '"';
      return s;
    };
    const lines = [headers.map(esc).join(',')];
    for (const r of rows) {
      const vals = Array.isArray(r) ? r : r.values;
      lines.push(headers.map((_, idx) => esc(vals[idx])).join(','));
    }
    const blob = new Blob(['\uFEFF' + lines.join('\r\n')], { type: 'text/csv;charset=utf-8' });
    triggerDownload(blob, filename.endsWith('.csv') ? filename : filename + '.csv');
  }

  function exportJson(data, filename) {
    const blob = new Blob([JSON.stringify(data, null, 2)], { type: 'application/json;charset=utf-8' });
    triggerDownload(blob, filename.endsWith('.json') ? filename : filename + '.json');
  }

  // CSV parser supporting quotes & CRLF
  function parseCsv(text) {
    const clean = text.replace(/^\uFEFF/, '');
    const rows = [];
    let row = [];
    let cur = '';
    let inQuotes = false;
    for (let i = 0; i < clean.length; i++) {
      const ch = clean[i];
      if (inQuotes) {
        if (ch === '"') {
          if (clean[i + 1] === '"') { cur += '"'; i++; }
          else inQuotes = false;
        } else cur += ch;
      } else {
        if (ch === '"') inQuotes = true;
        else if (ch === ',') { row.push(cur); cur = ''; }
        else if (ch === '\r') {
          if (clean[i + 1] === '\n') i++;
          row.push(cur); cur = ''; rows.push(row); row = [];
        } else if (ch === '\n') {
          row.push(cur); cur = ''; rows.push(row); row = [];
        } else cur += ch;
      }
    }
    if (cur.length > 0 || row.length > 0) {
      row.push(cur);
      rows.push(row);
    }
    return rows.filter(r => r.some(c => String(c).trim() !== ''));
  }

  // Minimal ZIP reader + native DecompressionStream for XLSX import
  async function readZipEntries(arrayBuffer) {
    const view = new DataView(arrayBuffer);
    const bytes = new Uint8Array(arrayBuffer);
    const entries = {};
    let eocdOffset = -1;
    for (let i = bytes.length - 22; i >= Math.max(0, bytes.length - 65557); i--) {
      if (view.getUint32(i, true) === 0x06054b50) { eocdOffset = i; break; }
    }
    if (eocdOffset === -1) throw new Error('ملف ZIP/XLSX غير صالح');
    const cdOffset = view.getUint32(eocdOffset + 16, true);
    const totalEntries = view.getUint16(eocdOffset + 10, true);
    let ptr = cdOffset;

    for (let i = 0; i < totalEntries; i++) {
      if (view.getUint32(ptr, true) !== 0x02014b50) break;
      const method = view.getUint16(ptr + 10, true);
      const compSize = view.getUint32(ptr + 20, true);
      const nameLen = view.getUint16(ptr + 28, true);
      const extraLen = view.getUint16(ptr + 30, true);
      const commentLen = view.getUint16(ptr + 32, true);
      const localOff = view.getUint32(ptr + 42, true);
      const name = new TextDecoder().decode(bytes.subarray(ptr + 46, ptr + 46 + nameLen));
      ptr += 46 + nameLen + extraLen + commentLen;

      const lNameLen = view.getUint16(localOff + 26, true);
      const lExtraLen = view.getUint16(localOff + 28, true);
      const dataStart = localOff + 30 + lNameLen + lExtraLen;
      const compData = bytes.subarray(dataStart, dataStart + compSize);

      entries[name] = async () => {
        if (method === 0) return new TextDecoder().decode(compData);
        if (method === 8 && typeof DecompressionStream !== 'undefined') {
          const ds = new DecompressionStream('deflate-raw');
          const stream = new Blob([compData]).stream().pipeThrough(ds);
          const buf = await new Response(stream).arrayBuffer();
          return new TextDecoder().decode(buf);
        }
        throw new Error('طريقة ضغط الملف غير مدعومة في هذا المتصفح');
      };
    }
    return entries;
  }

  function colToIndex(letters) {
    let idx = 0;
    for (let i = 0; i < letters.length; i++) {
      idx = idx * 26 + (letters.charCodeAt(i) - 64);
    }
    return idx - 1;
  }

  function excelDateStr(num) {
    const n = Number(num);
    if (!Number.isFinite(n) || n < 1 || n > 100000) return String(num);
    const ms = Math.round((n - 25569) * 86400 * 1000);
    const dt = new Date(ms);
    const y = dt.getUTCFullYear();
    const m = String(dt.getUTCMonth() + 1).padStart(2, '0');
    const d = String(dt.getUTCDate()).padStart(2, '0');
    if (Math.abs(n - Math.round(n)) < 1e-6) return `${y}-${m}-${d}`;
    const hh = String(dt.getUTCHours()).padStart(2, '0');
    const mm = String(dt.getUTCMinutes()).padStart(2, '0');
    const ss = String(dt.getUTCSeconds()).padStart(2, '0');
    return `${y}-${m}-${d} ${hh}:${mm}:${ss}`;
  }

  async function importXlsx(arrayBuffer) {
    const entries = await readZipEntries(arrayBuffer);
    const parser = new DOMParser();

    let shared = [];
    if (entries['xl/sharedStrings.xml']) {
      const ssDoc = parser.parseFromString(await entries['xl/sharedStrings.xml'](), 'application/xml');
      const sis = ssDoc.getElementsByTagName('si');
      for (let i = 0; i < sis.length; i++) {
        const ts = sis[i].getElementsByTagName('t');
        let txt = '';
        for (let j = 0; j < ts.length; j++) txt += ts[j].textContent || '';
        shared.push(txt);
      }
    }

    const dateStyleIdx = new Set();
    if (entries['xl/styles.xml']) {
      const stDoc = parser.parseFromString(await entries['xl/styles.xml'](), 'application/xml');
      const customFmts = {};
      const nfs = stDoc.getElementsByTagName('numFmt');
      for (let i = 0; i < nfs.length; i++) {
        customFmts[nfs[i].getAttribute('numFmtId')] = nfs[i].getAttribute('formatCode') || '';
      }
      const xfsParent = stDoc.getElementsByTagName('cellXfs')[0];
      if (xfsParent) {
        const xfs = xfsParent.getElementsByTagName('xf');
        const stdDates = new Set([14, 15, 16, 17, 18, 19, 20, 21, 22, 45, 46, 47]);
        for (let i = 0; i < xfs.length; i++) {
          const fid = Number(xfs[i].getAttribute('numFmtId') || 0);
          const code = (customFmts[fid] || '').toLowerCase();
          if (stdDates.has(fid) || /(yy|mm|dd|hh)/.test(code)) dateStyleIdx.add(i);
        }
      }
    }

    const sheetKey = entries['xl/worksheets/sheet1.xml'] ? 'xl/worksheets/sheet1.xml' : Object.keys(entries).find(k => /^xl\/worksheets\/sheet\d+\.xml$/.test(k));
    if (!sheetKey) throw new Error('لم يتم العثور على ورقة عمل داخل ملف Excel');

    const wsDoc = parser.parseFromString(await entries[sheetKey](), 'application/xml');
    const rowEls = wsDoc.getElementsByTagName('row');
    const out = [];
    let maxCols = 0;

    for (let i = 0; i < rowEls.length; i++) {
      const cells = rowEls[i].getElementsByTagName('c');
      const rowArr = [];
      for (let j = 0; j < cells.length; j++) {
        const c = cells[j];
        const ref = c.getAttribute('r') || '';
        const m = ref.match(/^([A-Z]+)/);
        const colIdx = m ? colToIndex(m[1]) : j;
        if (colIdx + 1 > maxCols) maxCols = colIdx + 1;
        const type = c.getAttribute('t') || '';
        const styleId = Number(c.getAttribute('s') || 0);
        let val = '';
        if (type === 's') {
          const v = c.getElementsByTagName('v')[0];
          if (v) val = shared[Number(v.textContent)] || '';
        } else if (type === 'inlineStr') {
          const ts = c.getElementsByTagName('t');
          for (let k = 0; k < ts.length; k++) val += ts[k].textContent || '';
        } else if (type === 'str') {
          const v = c.getElementsByTagName('v')[0];
          if (v) val = v.textContent || '';
        } else {
          const v = c.getElementsByTagName('v')[0];
          if (v) {
            const raw = v.textContent || '';
            val = dateStyleIdx.has(styleId) ? excelDateStr(raw) : raw.replace(/\.0+$/, '');
          }
        }
        rowArr[colIdx] = val;
      }
      out.push(rowArr);
    }

    return out.map(r => {
      const fixed = new Array(maxCols).fill('');
      for (let i = 0; i < r.length; i++) fixed[i] = r[i] == null ? '' : String(r[i]);
      return fixed;
    });
  }

  global.XlsxIO = {
    exportXlsx,
    exportCsv,
    exportJson,
    parseCsv,
    importXlsx,
    triggerDownload
  };
})(window);
