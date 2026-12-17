// ==UserScript==
// @name         95306/ElementUI 表格一键导出 Excel
// @namespace    https://github.com/watereryu/95306-excel-exporter
// @version      1.0.0
// @description  将中国铁路95306网及同类 Element UI / Element Plus / 通用网页表格一键导出为标准 .xlsx 文件，支持还原省略号截断内容、自动跳过勾选/操作列、导出已勾选行及自动翻页导出全部数据。
// @author       watereryu
// @homepageURL  https://github.com/watereryu/95306-excel-exporter
// @supportURL   https://github.com/watereryu/95306-excel-exporter/issues
// @updateURL    https://raw.githubusercontent.com/watereryu/95306-excel-exporter/main/95306-table-export-excel.user.js
// @downloadURL  https://raw.githubusercontent.com/watereryu/95306-excel-exporter/main/95306-table-export-excel.user.js
// @license      MIT
// @match        https://ec.95306.cn/*
// @match        http://ec.95306.cn/*
// @grant        none
// @run-at       document-idle
// ==/UserScript==

(function () {
    'use strict';

    if (window.__TM_TABLE_EXPORT_XLSX__) {
        return;
    }
    window.__TM_TABLE_EXPORT_XLSX__ = true;

    const STORAGE_POS_KEY = '__tm_95306_export_pos__';
    const STORAGE_OPTS_KEY = '__tm_95306_export_opts__';
    const ROOT_ID = 'tm-xlexp-root';
    const STYLE_ID = 'tm-xlexp-style';

    const sleep = (ms) => new Promise((resolve) => setTimeout(resolve, ms));

    // =========================================================================
    // Module A: Pure-JS Standard OOXML (.xlsx) Builder
    // =========================================================================

    const textEncoder = new TextEncoder();

    const CRC_TABLE = (() => {
        const table = new Uint32Array(256);
        for (let i = 0; i < 256; i++) {
            let c = i;
            for (let k = 0; k < 8; k++) {
                c = (c & 1) ? (0xEDB88320 ^ (c >>> 1)) : (c >>> 1);
            }
            table[i] = c >>> 0;
        }
        return table;
    })();

    function crc32(bytes) {
        let crc = 0xFFFFFFFF;
        for (let i = 0; i < bytes.length; i++) {
            crc = CRC_TABLE[(crc ^ bytes[i]) & 0xFF] ^ (crc >>> 8);
        }
        return (crc ^ 0xFFFFFFFF) >>> 0;
    }

    function getDosDateTime(date = new Date()) {
        const year = Math.max(1980, date.getFullYear());
        const dosTime =
            ((date.getHours() & 0x1F) << 11) |
            ((date.getMinutes() & 0x3F) << 5) |
            ((date.getSeconds() >> 1) & 0x1F);
        const dosDate =
            (((year - 1980) & 0x7F) << 9) |
            (((date.getMonth() + 1) & 0x0F) << 5) |
            (date.getDate() & 0x1F);
        return { dosTime, dosDate };
    }

    function createZip(entries) {
        const localChunks = [];
        const centralChunks = [];
        let offset = 0;
        const { dosTime, dosDate } = getDosDateTime();

        for (const entry of entries) {
            const nameBytes = textEncoder.encode(entry.name);
            const data = entry.data instanceof Uint8Array ? entry.data : textEncoder.encode(String(entry.data));
            const crc = crc32(data);
            const size = data.length;

            // Local File Header (30 bytes + filename)
            const localHeader = new Uint8Array(30 + nameBytes.length);
            const ldv = new DataView(localHeader.buffer);
            ldv.setUint32(0, 0x04034B50, true); // signature
            ldv.setUint16(4, 20, true);         // version needed
            ldv.setUint16(6, 0x0800, true);     // UTF-8 filename flag
            ldv.setUint16(8, 0, true);          // compression: Store
            ldv.setUint16(10, dosTime, true);
            ldv.setUint16(12, dosDate, true);
            ldv.setUint32(14, crc, true);
            ldv.setUint32(18, size, true);
            ldv.setUint32(22, size, true);
            ldv.setUint16(26, nameBytes.length, true);
            ldv.setUint16(28, 0, true);         // extra field length
            localHeader.set(nameBytes, 30);

            localChunks.push(localHeader, data);

            // Central Directory Header (46 bytes + filename)
            const centralHeader = new Uint8Array(46 + nameBytes.length);
            const cdv = new DataView(centralHeader.buffer);
            cdv.setUint32(0, 0x02014B50, true); // signature
            cdv.setUint16(4, 20, true);         // version made by
            cdv.setUint16(6, 20, true);         // version needed
            cdv.setUint16(8, 0x0800, true);     // UTF-8 filename flag
            cdv.setUint16(10, 0, true);         // compression: Store
            cdv.setUint16(12, dosTime, true);
            cdv.setUint16(14, dosDate, true);
            cdv.setUint32(16, crc, true);
            cdv.setUint32(20, size, true);
            cdv.setUint32(24, size, true);
            cdv.setUint16(28, nameBytes.length, true);
            cdv.setUint16(30, 0, true);         // extra field length
            cdv.setUint16(32, 0, true);         // comment length
            cdv.setUint16(34, 0, true);         // disk number start
            cdv.setUint16(36, 0, true);         // internal attrs
            cdv.setUint32(38, 0, true);         // external attrs
            cdv.setUint32(42, offset, true);    // local header offset
            centralHeader.set(nameBytes, 46);

            centralChunks.push(centralHeader);
            offset += localHeader.length + size;
        }

        const centralDirSize = centralChunks.reduce((acc, c) => acc + c.length, 0);

        // End of Central Directory Record (22 bytes)
        const eocd = new Uint8Array(22);
        const edv = new DataView(eocd.buffer);
        edv.setUint32(0, 0x06054B50, true);
        edv.setUint16(4, 0, true);
        edv.setUint16(6, 0, true);
        edv.setUint16(8, entries.length, true);
        edv.setUint16(10, entries.length, true);
        edv.setUint32(12, centralDirSize, true);
        edv.setUint32(16, offset, true);
        edv.setUint16(20, 0, true);

        const totalSize = offset + centralDirSize + eocd.length;
        const result = new Uint8Array(totalSize);
        let pos = 0;
        for (const chunk of localChunks) {
            result.set(chunk, pos);
            pos += chunk.length;
        }
        for (const chunk of centralChunks) {
            result.set(chunk, pos);
            pos += chunk.length;
        }
        result.set(eocd, pos);
        return result;
    }

    function escapeXml(str) {
        return String(str ?? '')
            .replace(/[\x00-\x08\x0B\x0C\x0E-\x1F\uFFFE\uFFFF]/g, '')
            .replace(/&/g, '&amp;')
            .replace(/</g, '&lt;')
            .replace(/>/g, '&gt;')
            .replace(/"/g, '&quot;')
            .replace(/'/g, '&apos;');
    }

    function colToLetter(idx) {
        let n = idx + 1;
        let letters = '';
        while (n > 0) {
            const rem = (n - 1) % 26;
            letters = String.fromCharCode(65 + rem) + letters;
            n = Math.floor((n - 1) / 26);
        }
        return letters;
    }

    function calcDisplayWidth(str) {
        const s = String(str ?? '');
        let maxLineWidth = 0;
        for (const line of s.split(/\r?\n/)) {
            let w = 0;
            for (const ch of line) {
                w += /[\u2E80-\u9FFF\uF900-\uFAFF\uFF00-\uFFEF]/.test(ch) ? 2 : 1;
            }
            if (w > maxLineWidth) {
                maxLineWidth = w;
            }
        }
        return maxLineWidth;
    }

    const TEXT_HEADER_RE = /(号|编号|代码|编码|电话|手机|身份证|账号|卡号|批次|箱号|车号|运单|订单|合同|邮编|时间|日期|年|月)/i;

    function shouldWriteAsNumber(header, val) {
        if (val === null || val === undefined) {
            return false;
        }
        const raw = typeof val === 'number'
            ? (Number.isFinite(val) ? String(val) : '')
            : String(val).trim();

        if (!raw || raw.length > 11) {
            return false;
        }
        if (!/^-?(0|[1-9]\d*)(\.\d+)?$/.test(raw)) {
            return false;
        }
        const h = String(header ?? '').trim();
        if (/^序号$/.test(h)) {
            return true;
        }
        return !TEXT_HEADER_RE.test(h);
    }

    function sanitizeSheetName(sheetName) {
        const cleaned = String(sheetName ?? 'Sheet1')
            .replace(/[:\\/?*\[\]]/g, '_')
            .trim()
            .slice(0, 31);
        return cleaned || 'Sheet1';
    }

    function buildXlsxUint8Array(headers, rows, sheetName = 'Sheet1') {
        const safeHeaders = headers.length > 0 ? headers : ['数据'];
        const safeRows = rows || [];
        const colCount = safeHeaders.length;
        const totalRows = safeRows.length + 1;
        const lastCol = colToLetter(colCount - 1);
        const cleanSheetName = sanitizeSheetName(sheetName);

        // Compute column widths clamped to [10, 50] with +4 padding
        const colWidths = safeHeaders.map((h, cIdx) => {
            let maxW = calcDisplayWidth(h);
            for (let r = 0; r < safeRows.length; r++) {
                const cellVal = safeRows[r] && safeRows[r][cIdx] !== undefined ? safeRows[r][cIdx] : '';
                const w = calcDisplayWidth(cellVal);
                if (w > maxW) {
                    maxW = w;
                }
            }
            return Math.min(50, Math.max(10, maxW + 4));
        });

        const colsXml = colWidths
            .map((w, i) => `<col min="${i + 1}" max="${i + 1}" width="${w.toFixed(2)}" customWidth="1"/>`)
            .join('');

        const rowXmlParts = [];

        // Header row (row 1, style s="2")
        let headerCells = '';
        for (let c = 0; c < colCount; c++) {
            const ref = `${colToLetter(c)}1`;
            headerCells += `<c r="${ref}" t="inlineStr" s="2"><is><t xml:space="preserve">${escapeXml(safeHeaders[c])}</t></is></c>`;
        }
        rowXmlParts.push(`<row r="1" ht="26" customHeight="1">${headerCells}</row>`);

        // Data rows
        for (let r = 0; r < safeRows.length; r++) {
            const rowNum = r + 2;
            const isOdd = (r % 2) === 1;
            const rowData = safeRows[r] || [];
            let cellsXml = '';

            for (let c = 0; c < colCount; c++) {
                const ref = `${colToLetter(c)}${rowNum}`;
                const val = rowData[c] === undefined || rowData[c] === null ? '' : rowData[c];
                if (shouldWriteAsNumber(safeHeaders[c], val)) {
                    const numStr = typeof val === 'number' ? String(val) : String(val).trim();
                    const styleIdx = isOdd ? 5 : 4;
                    cellsXml += `<c r="${ref}" s="${styleIdx}"><v>${numStr}</v></c>`;
                } else {
                    const strVal = String(val);
                    const styleIdx = isOdd ? 3 : 1;
                    cellsXml += `<c r="${ref}" t="inlineStr" s="${styleIdx}"><is><t xml:space="preserve">${escapeXml(strVal)}</t></is></c>`;
                }
            }
            rowXmlParts.push(`<row r="${rowNum}" ht="21" customHeight="1">${cellsXml}</row>`);
        }

        const contentTypesXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
</Types>`;

        const rootRelsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>`;

        const workbookXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets>
    <sheet name="${escapeXml(cleanSheetName)}" sheetId="1" r:id="rId1"/>
  </sheets>
</workbook>`;

        const workbookRelsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
</Relationships>`;

        const stylesXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <fonts count="2">
    <font>
      <sz val="10"/>
      <color rgb="FF222222"/>
      <name val="Microsoft YaHei"/>
    </font>
    <font>
      <b/>
      <sz val="10"/>
      <color rgb="FFFFFFFF"/>
      <name val="Microsoft YaHei"/>
    </font>
  </fonts>
  <fills count="4">
    <fill><patternFill patternType="none"/></fill>
    <fill><patternFill patternType="gray125"/></fill>
    <fill>
      <patternFill patternType="solid">
        <fgColor rgb="FF2F6FD6"/>
        <bgColor indexed="64"/>
      </patternFill>
    </fill>
    <fill>
      <patternFill patternType="solid">
        <fgColor rgb="FFF7FAFF"/>
        <bgColor indexed="64"/>
      </patternFill>
    </fill>
  </fills>
  <borders count="2">
    <border><left/><right/><top/><bottom/><diagonal/></border>
    <border>
      <left style="thin"><color rgb="FFD9E1EC"/></left>
      <right style="thin"><color rgb="FFD9E1EC"/></right>
      <top style="thin"><color rgb="FFD9E1EC"/></top>
      <bottom style="thin"><color rgb="FFD9E1EC"/></bottom>
      <diagonal/>
    </border>
  </borders>
  <cellStyleXfs count="1">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>
  </cellStyleXfs>
  <cellXfs count="6">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>
    <xf numFmtId="49" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1">
      <alignment horizontal="left" vertical="center" wrapText="0"/>
    </xf>
    <xf numFmtId="0" fontId="1" fillId="2" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1">
      <alignment horizontal="center" vertical="center" wrapText="1"/>
    </xf>
    <xf numFmtId="49" fontId="0" fillId="3" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1">
      <alignment horizontal="left" vertical="center" wrapText="0"/>
    </xf>
    <xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1">
      <alignment horizontal="right" vertical="center"/>
    </xf>
    <xf numFmtId="0" fontId="0" fillId="3" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1">
      <alignment horizontal="right" vertical="center"/>
    </xf>
  </cellXfs>
  <cellStyles count="1">
    <cellStyle name="Normal" xfId="0" builtinId="0"/>
  </cellStyles>
</styleSheet>`;

        const worksheetXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <dimension ref="A1:${lastCol}${totalRows}"/>
  <sheetViews>
    <sheetView tabSelected="1" workbookViewId="0">
      <pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/>
    </sheetView>
  </sheetViews>
  <sheetFormatPr defaultRowHeight="21"/>
  <cols>${colsXml}</cols>
  <sheetData>${rowXmlParts.join('')}</sheetData>
  <autoFilter ref="A1:${lastCol}${totalRows}"/>
</worksheet>`;

        return createZip([
            { name: '[Content_Types].xml', data: textEncoder.encode(contentTypesXml) },
            { name: '_rels/.rels', data: textEncoder.encode(rootRelsXml) },
            { name: 'xl/workbook.xml', data: textEncoder.encode(workbookXml) },
            { name: 'xl/_rels/workbook.xml.rels', data: textEncoder.encode(workbookRelsXml) },
            { name: 'xl/styles.xml', data: textEncoder.encode(stylesXml) },
            { name: 'xl/worksheets/sheet1.xml', data: textEncoder.encode(worksheetXml) }
        ]);
    }

    function downloadXlsx(headers, rows, filename, sheetName = 'Sheet1') {
        const bytes = buildXlsxUint8Array(headers, rows, sheetName);
        const safeName = String(filename || '导出数据.xlsx').replace(/[\\/:*?"<>|]/g, '_');
        const finalName = safeName.toLowerCase().endsWith('.xlsx') ? safeName : `${safeName}.xlsx`;

        const blob = new Blob([bytes], {
            type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
        });
        const url = URL.createObjectURL(blob);
        const a = document.createElement('a');
        a.href = url;
        a.download = finalName;
        a.style.display = 'none';
        document.body.appendChild(a);
        a.click();
        setTimeout(() => {
            a.remove();
            URL.revokeObjectURL(url);
        }, 1500);
        return bytes;
    }

    // =========================================================================
    // Module B: Table Detection & Extraction
    // =========================================================================

    const ACTION_HEADER_RE = /^(操作|动作|操作栏|管理|action|actions|operation)$/i;

    function isElementVisible(el) {
        if (!el || !el.isConnected) {
            return false;
        }
        try {
            const style = window.getComputedStyle(el);
            if (!style || style.display === 'none' || style.visibility === 'hidden' || parseFloat(style.opacity || '1') === 0) {
                return false;
            }
            const rect = el.getBoundingClientRect();
            return rect.width > 50 && rect.height > 30;
        } catch (_err) {
            return false;
        }
    }

    function isInsideOpenModal(el) {
        const modal = el.closest('.el-dialog__wrapper, .el-overlay, .ant-modal-wrap, .vxe-modal--wrapper, [role="dialog"]');
        return modal ? isElementVisible(modal) : false;
    }

    function extractCleanText(node, isHeader = false) {
        if (!node) {
            return '';
        }

        const parts = [];
        const walk = (curr) => {
            if (!curr) {
                return;
            }
            if (curr.nodeType === 3) {
                parts.push(curr.nodeValue || '');
                return;
            }
            if (curr.nodeType !== 1) {
                return;
            }

            const tag = curr.tagName;
            if (tag === 'STYLE' || tag === 'SCRIPT' || tag === 'NOSCRIPT' || tag === 'SVG') {
                return;
            }
            if (curr.hidden || (curr.style && curr.style.display === 'none')) {
                return;
            }
            const cls = curr.classList;
            if (cls) {
                if (cls.contains('el-checkbox') || cls.contains('el-radio') || cls.contains('vxe-cell--checkbox')) {
                    return;
                }
                if (isHeader && (
                    cls.contains('caret-wrapper') ||
                    cls.contains('el-table__column-filter-trigger') ||
                    cls.contains('vxe-cell--sort') ||
                    cls.contains('ant-table-column-sorter')
                )) {
                    return;
                }
            }
            if (tag === 'BR') {
                parts.push('\n');
                return;
            }

            const isBlock = tag === 'DIV' || tag === 'P' || tag === 'LI' || tag === 'TR';
            if (isBlock && parts.length > 0 && parts[parts.length - 1] !== '\n') {
                parts.push('\n');
            }
            for (let i = 0; i < curr.childNodes.length; i++) {
                walk(curr.childNodes[i]);
            }
            if (isBlock && parts.length > 0 && parts[parts.length - 1] !== '\n') {
                parts.push('\n');
            }
        };

        walk(node);

        let text = parts
            .join('')
            .replace(/\u00A0/g, ' ')
            .replace(/[ \t\r]+/g, ' ')
            .split('\n')
            .map((line) => line.trim())
            .filter(Boolean)
            .join('\n')
            .trim();

        if (!text && typeof node.querySelector === 'function') {
            const input = node.querySelector('input:not([type="checkbox"]):not([type="radio"]):not([type="hidden"]), textarea, select');
            if (input) {
                if (input.tagName === 'SELECT') {
                    const opt = input.options && input.options[input.selectedIndex];
                    text = opt ? (opt.textContent || '').trim() : (input.value || '').trim();
                } else {
                    text = String(input.value ?? '').trim();
                }
            }
        }

        return text;
    }

    function resolveHeaderGrid(thead) {
        if (!thead) {
            return [];
        }
        const rows = Array.from(thead.querySelectorAll('tr'));
        if (rows.length === 0) {
            return [];
        }

        const grid = [];
        for (let r = 0; r < rows.length; r++) {
            if (!grid[r]) {
                grid[r] = [];
            }
            let c = 0;
            const cells = Array.from(rows[r].children).filter((el) => el.tagName === 'TH' || el.tagName === 'TD');
            for (const cell of cells) {
                while (grid[r][c]) {
                    c++;
                }
                const rowspan = Math.max(1, parseInt(cell.getAttribute('rowspan') || '1', 10) || 1);
                const colspan = Math.max(1, parseInt(cell.getAttribute('colspan') || '1', 10) || 1);
                const text = extractCleanText(cell, true);

                for (let dr = 0; dr < rowspan; dr++) {
                    if (!grid[r + dr]) {
                        grid[r + dr] = [];
                    }
                    for (let dc = 0; dc < colspan; dc++) {
                        grid[r + dr][c + dc] = { text, th: cell };
                    }
                }
                c += colspan;
            }
        }

        const maxCols = grid.reduce((m, row) => Math.max(m, row.length), 0);
        const result = [];
        for (let c = 0; c < maxCols; c++) {
            const labels = [];
            let leafTh = null;
            for (let r = 0; r < grid.length; r++) {
                const entry = grid[r][c];
                if (!entry) {
                    continue;
                }
                leafTh = entry.th;
                if (entry.text && labels[labels.length - 1] !== entry.text) {
                    labels.push(entry.text);
                }
            }
            result.push({
                colIndex: c,
                label: labels.join(' / '),
                th: leafTh
            });
        }
        return result;
    }

    function getElTableVueMeta(elTable) {
        const meta = { tableData: null, vueCols: null, vueSelection: null };
        try {
            // Vue 2 (Element UI)
            const vm = elTable.__vue__;
            if (vm) {
                meta.tableData = vm.tableData || vm.store?.states?.data || vm.data || null;
                meta.vueCols = vm.store?.states?.columns || vm.columns || null;
                meta.vueSelection = vm.store?.states?.selection || vm.selection || null;
                return meta;
            }
            // Vue 3 (Element Plus)
            const comp = elTable.__vueParentComponent;
            if (comp) {
                const states = comp.setupState?.store?.states || comp.ctx?.store?.states;
                meta.tableData = states?.data?.value || comp.props?.data || null;
                meta.vueCols = states?.columns?.value || null;
                meta.vueSelection = states?.selection?.value || null;
            }
        } catch (_err) {
            // Ignore read errors on proxy/private Vue internals
        }
        return meta;
    }

    function getByPath(obj, propPath) {
        if (!obj || !propPath || typeof propPath !== 'string') {
            return undefined;
        }
        const parts = propPath.split('.');
        let curr = obj;
        for (const key of parts) {
            if (curr === null || curr === undefined || typeof curr !== 'object') {
                return undefined;
            }
            curr = curr[key];
        }
        return curr;
    }

    function normalizeForCompare(str) {
        return String(str ?? '')
            .replace(/\u00A0/g, ' ')
            .replace(/[ \t\r]+/g, ' ')
            .trim();
    }

    function getTooltipContentFromVue(node) {
        try {
            const vm = node.__vue__;
            if (vm) {
                if (typeof vm.content === 'string') return vm.content;
                if (typeof vm.$props?.content === 'string') return vm.$props.content;
                if (typeof vm._props?.content === 'string') return vm._props.content;
            }
            const comp = node.__vueParentComponent;
            if (comp) {
                if (typeof comp.props?.content === 'string') return comp.props.content;
                if (typeof comp.ctx?.content === 'string') return comp.ctx.content;
            }
        } catch (_err) {
            // Ignore
        }
        return null;
    }

    function recoverTruncatedText(domText, td, vueRow, vueCol) {
        if (!domText || !/(?:\.\.\.|…)$/.test(domText)) {
            return domText;
        }
        const prefix = domText.replace(/(?:\.\.\.|…)+$/, '').trim();
        if (!prefix) {
            return domText;
        }

        const isFullMatch = (candidate) => {
            if (typeof candidate !== 'string') {
                return false;
            }
            const norm = normalizeForCompare(candidate);
            return norm.length > domText.length && norm.startsWith(prefix);
        };

        // 1. Check DOM title / data-original-title / aria-label on td and descendants
        const nodes = td ? [td, ...td.querySelectorAll('*')] : [];
        for (const el of nodes) {
            for (const attr of ['title', 'data-original-title', 'aria-label']) {
                const attrVal = el.getAttribute && el.getAttribute(attr);
                if (isFullMatch(attrVal)) {
                    return normalizeForCompare(attrVal);
                }
            }
        }

        // 2. Check Vue el-tooltip / el-popover child components
        for (const el of nodes) {
            const tipContent = getTooltipContentFromVue(el);
            if (isFullMatch(tipContent)) {
                return normalizeForCompare(tipContent);
            }
        }

        // 3. Check vueRow[vueCol.property] (supporting dot paths)
        if (vueRow && typeof vueRow === 'object') {
            const prop = vueCol?.property || vueCol?.prop;
            if (prop) {
                const propVal = getByPath(vueRow, prop);
                if (isFullMatch(propVal)) {
                    return normalizeForCompare(propVal);
                }
            }

            // 4. Fallback scan of vueRow string values when prefix length >= 3 (handles scoped slots without prop)
            if (prefix.length >= 3) {
                const values = Object.values(vueRow);
                for (const val of values) {
                    if (isFullMatch(val)) {
                        return normalizeForCompare(val);
                    }
                    if (val && typeof val === 'object' && !Array.isArray(val)) {
                        for (const nested of Object.values(val)) {
                            if (isFullMatch(nested)) {
                                return normalizeForCompare(nested);
                            }
                        }
                    }
                }
            }
        }

        return domText;
    }

    function getDirectElWrapper(elTable, selector) {
        const candidates = elTable.querySelectorAll(selector);
        for (const el of candidates) {
            if (el.closest('.el-table') === elTable) {
                return el;
            }
        }
        return null;
    }

    function getDirectElRows(wrapper, elTable) {
        if (!wrapper) {
            return [];
        }
        const rows = Array.from(wrapper.querySelectorAll('tbody > tr.el-table__row'))
            .filter((tr) => tr.closest('.el-table') === elTable);
        if (rows.length > 0) {
            return rows;
        }
        return Array.from(wrapper.querySelectorAll('tbody > tr:not(.el-table__expanded-row)'))
            .filter((tr) => tr.closest('.el-table') === elTable);
    }

    function isRowCheckedInDom(tr) {
        if (!tr) {
            return false;
        }
        return Boolean(
            tr.querySelector('.el-checkbox.is-checked') ||
            tr.querySelector('input[type="checkbox"]:checked') ||
            tr.querySelector('.vxe-checkbox.is--checked') ||
            tr.querySelector('.ant-checkbox-checked')
        );
    }

    function extractElTable(elTable, options = {}) {
        const onlySelected = Boolean(options.onlySelected);
        const excludeActionCol = options.excludeActionCol !== false;

        const headerWrapper = getDirectElWrapper(elTable, '.el-table__header-wrapper');
        const bodyWrapper = getDirectElWrapper(elTable, '.el-table__body-wrapper');
        const fixedLeftWrapper = getDirectElWrapper(elTable, '.el-table__fixed');
        const fixedRightWrapper = getDirectElWrapper(elTable, '.el-table__fixed-right');

        const { tableData, vueCols, vueSelection } = getElTableVueMeta(elTable);
        const thead = headerWrapper ? headerWrapper.querySelector('thead') : elTable.querySelector('thead');
        const rawHeaders = resolveHeaderGrid(thead);

        const keptCols = [];
        let selectionColId = null;

        for (let i = 0; i < rawHeaders.length; i++) {
            const hInfo = rawHeaders[i];
            const th = hInfo.th;
            if (th && th.classList.contains('gutter')) {
                continue;
            }
            const colIdMatch = th ? th.className.match(/el-table_\d+_column_\d+/) : null;
            const colId = colIdMatch ? colIdMatch[0] : null;

            let vueCol = null;
            if (Array.isArray(vueCols)) {
                if (colId) {
                    vueCol = vueCols.find((vc) => vc && vc.id === colId) || null;
                }
                if (!vueCol && i < vueCols.length) {
                    vueCol = vueCols[i];
                }
            }

            const isSelection =
                (th && th.classList.contains('el-table-column--selection')) ||
                vueCol?.type === 'selection' ||
                (!hInfo.label && th && Boolean(th.querySelector('.el-checkbox, input[type="checkbox"]')));

            if (isSelection) {
                selectionColId = colId;
                continue;
            }

            const isExpand =
                (th && th.classList.contains('el-table__expand-column')) ||
                vueCol?.type === 'expand';
            if (isExpand) {
                continue;
            }

            const label = hInfo.label || (vueCol?.label ? String(vueCol.label).trim() : '');
            if (excludeActionCol && ACTION_HEADER_RE.test(label)) {
                continue;
            }

            keptCols.push({
                label: label || `列${keptCols.length + 1}`,
                colIndex: hInfo.colIndex,
                colId,
                vueCol
            });
        }

        const bodyRows = getDirectElRows(bodyWrapper, elTable);
        const fixedLeftRows = getDirectElRows(fixedLeftWrapper, elTable);
        const fixedRightRows = getDirectElRows(fixedRightWrapper, elTable);
        const selectionSet = Array.isArray(vueSelection) ? new Set(vueSelection) : null;

        const rows = [];
        let selectedCount = 0;

        for (let r = 0; r < bodyRows.length; r++) {
            const tr = bodyRows[r];
            const fLeftTr = fixedLeftRows[r] || null;
            const fRightTr = fixedRightRows[r] || null;
            const vueRow = Array.isArray(tableData) && r < tableData.length ? tableData[r] : null;

            const checked =
                (selectionSet && vueRow && selectionSet.has(vueRow)) ||
                isRowCheckedInDom(tr) ||
                isRowCheckedInDom(fLeftTr) ||
                isRowCheckedInDom(fRightTr) ||
                (selectionColId ? isRowCheckedInDom(tr.querySelector(`td.${selectionColId}`)) : false);

            if (checked) {
                selectedCount++;
            }
            if (onlySelected && !checked) {
                continue;
            }

            const rowCells = [];
            for (const col of keptCols) {
                let td = col.colId ? tr.querySelector(`td.${col.colId}`) : null;
                if (!td) {
                    const tds = tr.querySelectorAll(':scope > td');
                    td = tds[col.colIndex] || null;
                }

                if (!td || td.classList.contains('is-hidden')) {
                    const findTwin = (altTr) => {
                        if (!altTr) return null;
                        let candidate = col.colId ? altTr.querySelector(`td.${col.colId}`) : null;
                        if (!candidate) {
                            const tds = altTr.querySelectorAll(':scope > td');
                            candidate = tds[col.colIndex] || null;
                        }
                        return candidate && !candidate.classList.contains('is-hidden') ? candidate : null;
                    };
                    td = findTwin(fLeftTr) || findTwin(fRightTr) || td;
                }

                const domText = extractCleanText(td, false);
                const finalText = recoverTruncatedText(domText, td, vueRow, col.vueCol);
                rowCells.push(finalText);
            }
            rows.push(rowCells);
        }

        return {
            headers: keptCols.map((c) => c.label),
            rows,
            totalRows: bodyRows.length,
            selectedCount
        };
    }

    function extractVxeTable(vxeTable, options = {}) {
        const onlySelected = Boolean(options.onlySelected);
        const excludeActionCol = options.excludeActionCol !== false;

        const headerWrapper = vxeTable.querySelector('.vxe-table--header-wrapper');
        const bodyWrapper = vxeTable.querySelector('.vxe-table--body-wrapper');
        const fixedLeft = vxeTable.querySelector('.vxe-table--fixed-left-wrapper');
        const fixedRight = vxeTable.querySelector('.vxe-table--fixed-right-wrapper');

        const thead = headerWrapper ? headerWrapper.querySelector('thead') : vxeTable.querySelector('thead');
        const rawHeaders = resolveHeaderGrid(thead);

        let vueData = null;
        try {
            const vm = vxeTable.__vue__ || vxeTable.__vueParentComponent?.ctx;
            vueData = vm?.afterFullData || vm?.tableData || vm?.data || null;
        } catch (_err) {
            // Ignore
        }

        const keptCols = [];
        for (const hInfo of rawHeaders) {
            const th = hInfo.th;
            if (th && (th.classList.contains('col--checkbox') || th.classList.contains('col--radio') || th.classList.contains('col--expand'))) {
                continue;
            }
            if (!hInfo.label && th && th.querySelector('.vxe-checkbox, input[type="checkbox"]')) {
                continue;
            }
            if (excludeActionCol && ACTION_HEADER_RE.test(hInfo.label)) {
                continue;
            }
            const colId = th ? th.getAttribute('colid') : null;
            keptCols.push({
                label: hInfo.label || `列${keptCols.length + 1}`,
                colIndex: hInfo.colIndex,
                colId
            });
        }

        const bodyRows = bodyWrapper ? Array.from(bodyWrapper.querySelectorAll('tbody > tr.vxe-body--row')) : [];
        const fLeftRows = fixedLeft ? Array.from(fixedLeft.querySelectorAll('tbody > tr.vxe-body--row')) : [];
        const fRightRows = fixedRight ? Array.from(fixedRight.querySelectorAll('tbody > tr.vxe-body--row')) : [];

        const rows = [];
        let selectedCount = 0;

        for (let r = 0; r < bodyRows.length; r++) {
            const tr = bodyRows[r];
            const fLeftTr = fLeftRows[r] || null;
            const fRightTr = fRightRows[r] || null;
            const checked = isRowCheckedInDom(tr) || isRowCheckedInDom(fLeftTr);
            if (checked) selectedCount++;
            if (onlySelected && !checked) continue;

            const vueRow = Array.isArray(vueData) && r < vueData.length ? vueData[r] : null;
            const rowCells = [];
            for (const col of keptCols) {
                let td = col.colId ? tr.querySelector(`td[colid="${col.colId}"]`) : tr.querySelectorAll(':scope > td')[col.colIndex];
                if (!td || td.classList.contains('col--hidden')) {
                    const alt = (altTr) => {
                        if (!altTr) return null;
                        const c = col.colId ? altTr.querySelector(`td[colid="${col.colId}"]`) : altTr.querySelectorAll(':scope > td')[col.colIndex];
                        return c && !c.classList.contains('col--hidden') ? c : null;
                    };
                    td = alt(fLeftTr) || alt(fRightTr) || td;
                }
                const domText = extractCleanText(td, false);
                rowCells.push(recoverTruncatedText(domText, td, vueRow, null));
            }
            rows.push(rowCells);
        }

        return {
            headers: keptCols.map((c) => c.label),
            rows,
            totalRows: bodyRows.length,
            selectedCount
        };
    }

    function extractAntTable(antWrapper, options = {}) {
        const onlySelected = Boolean(options.onlySelected);
        const excludeActionCol = options.excludeActionCol !== false;

        const thead = antWrapper.querySelector('.ant-table-thead');
        const rawHeaders = resolveHeaderGrid(thead);
        const keptCols = [];

        for (const hInfo of rawHeaders) {
            const th = hInfo.th;
            if (th && (th.classList.contains('ant-table-selection-column') || th.classList.contains('ant-table-expand-icon-col'))) {
                continue;
            }
            if (!hInfo.label && th && th.querySelector('.ant-checkbox, input[type="checkbox"]')) {
                continue;
            }
            if (excludeActionCol && ACTION_HEADER_RE.test(hInfo.label)) {
                continue;
            }
            keptCols.push({
                label: hInfo.label || `列${keptCols.length + 1}`,
                colIndex: hInfo.colIndex
            });
        }

        const bodyRows = Array.from(
            antWrapper.querySelectorAll('.ant-table-tbody > tr:not(.ant-table-measure-row):not(.ant-table-placeholder):not(.ant-table-expanded-row)')
        );
        const rows = [];
        let selectedCount = 0;

        for (const tr of bodyRows) {
            const checked = isRowCheckedInDom(tr) || tr.classList.contains('ant-table-row-selected');
            if (checked) selectedCount++;
            if (onlySelected && !checked) continue;

            const tds = tr.querySelectorAll(':scope > td');
            const rowCells = keptCols.map((col) => {
                const td = tds[col.colIndex] || null;
                return recoverTruncatedText(extractCleanText(td, false), td, null, null);
            });
            rows.push(rowCells);
        }

        return {
            headers: keptCols.map((c) => c.label),
            rows,
            totalRows: bodyRows.length,
            selectedCount
        };
    }

    function extractGenericTable(tableEl, options = {}) {
        const onlySelected = Boolean(options.onlySelected);
        const excludeActionCol = options.excludeActionCol !== false;

        let thead = tableEl.querySelector('thead');
        let bodyRows = Array.from(tableEl.querySelectorAll('tbody > tr'));
        let rawHeaders = resolveHeaderGrid(thead);

        if (rawHeaders.length === 0 && bodyRows.length > 0) {
            const firstCells = Array.from(bodyRows[0].children).filter((c) => c.tagName === 'TH' || c.tagName === 'TD');
            rawHeaders = firstCells.map((cell, idx) => ({
                colIndex: idx,
                label: extractCleanText(cell, true),
                th: cell
            }));
            bodyRows = bodyRows.slice(1);
        }

        const keptCols = [];
        for (const hInfo of rawHeaders) {
            const th = hInfo.th;
            if (!hInfo.label && th && th.querySelector('input[type="checkbox"], input[type="radio"]')) {
                continue;
            }
            if (excludeActionCol && ACTION_HEADER_RE.test(hInfo.label)) {
                continue;
            }
            keptCols.push({
                label: hInfo.label || `列${keptCols.length + 1}`,
                colIndex: hInfo.colIndex
            });
        }

        const rows = [];
        let selectedCount = 0;

        for (const tr of bodyRows) {
            const checked = isRowCheckedInDom(tr);
            if (checked) selectedCount++;
            if (onlySelected && !checked) continue;

            const cells = Array.from(tr.children).filter((c) => c.tagName === 'TD' || c.tagName === 'TH');
            const rowCells = keptCols.map((col) => {
                const td = cells[col.colIndex] || null;
                return recoverTruncatedText(extractCleanText(td, false), td, null, null);
            });
            rows.push(rowCells);
        }

        return {
            headers: keptCols.map((c) => c.label),
            rows,
            totalRows: bodyRows.length,
            selectedCount
        };
    }

    function extractTable(tableInfo, options = {}) {
        if (!tableInfo || !tableInfo.element) {
            return { headers: [], rows: [], totalRows: 0, selectedCount: 0 };
        }
        switch (tableInfo.type) {
            case 'el-table':
                return extractElTable(tableInfo.element, options);
            case 'vxe-table':
                return extractVxeTable(tableInfo.element, options);
            case 'ant-table':
                return extractAntTable(tableInfo.element, options);
            default:
                return extractGenericTable(tableInfo.element, options);
        }
    }

    function findVisibleTables() {
        const candidates = [];
        const seen = new Set();

        const register = (el, type) => {
            if (!el || seen.has(el) || !isElementVisible(el)) {
                return;
            }
            seen.add(el);
            const probe = extractTable({ type, element: el }, { onlySelected: false, excludeActionCol: true });
            if (probe.headers.length === 0 || (probe.totalRows === 0 && probe.headers.length < 2)) {
                return;
            }
            candidates.push({
                id: `${type}-${candidates.length + 1}`,
                type,
                element: el,
                inModal: isInsideOpenModal(el),
                rowCount: probe.totalRows,
                colCount: probe.headers.length,
                selectedCount: probe.selectedCount
            });
        };

        for (const el of document.querySelectorAll('.el-table')) {
            if (!el.closest('.el-table') || el.parentElement?.closest('.el-table') === null) {
                register(el, 'el-table');
            }
        }
        for (const el of document.querySelectorAll('.vxe-table')) {
            register(el, 'vxe-table');
        }
        for (const el of document.querySelectorAll('.ant-table-wrapper')) {
            register(el, 'ant-table');
        }
        for (const el of document.querySelectorAll('table')) {
            if (el.closest('.el-table, .vxe-table, .ant-table-wrapper')) {
                continue;
            }
            register(el, 'generic');
        }

        candidates.sort((a, b) => {
            if (a.inModal !== b.inModal) return a.inModal ? -1 : 1;
            if (b.rowCount !== a.rowCount) return b.rowCount - a.rowCount;
            return b.colCount - a.colCount;
        });

        return candidates.map((item, idx) => ({
            ...item,
            label: `${item.inModal ? '弹窗' : ''}表格${idx + 1} (${item.rowCount}行·${item.colCount}列)`
        }));
    }

    // =========================================================================
    // Module C: Multi-Page Pagination Exporter
    // =========================================================================

    function findPagination(tableEl) {
        if (!tableEl) {
            return null;
        }
        const modal = tableEl.closest('.el-dialog__wrapper, .el-overlay, .ant-modal-wrap, .vxe-modal--wrapper, [role="dialog"]');
        const selector = '.el-pagination, .ant-pagination, .vxe-pager';

        let curr = tableEl.parentElement;
        for (let depth = 0; depth < 6 && curr; depth++) {
            const pagers = Array.from(curr.querySelectorAll(selector)).filter((p) => isElementVisible(p));
            if (pagers.length > 0) {
                return pagers[0];
            }
            if (curr === modal || curr === document.body) {
                break;
            }
            curr = curr.parentElement;
        }

        const scope = modal || document.body;
        const fallback = Array.from(scope.querySelectorAll(selector)).filter((p) => isElementVisible(p));
        return fallback[0] || null;
    }

    function getPaginationState(paginationEl) {
        if (!paginationEl) {
            return { currentPage: 1, nextBtn: null, hasNext: false, firstPageEl: null, totalHint: '' };
        }

        if (paginationEl.classList.contains('ant-pagination')) {
            const activeEl = paginationEl.querySelector('.ant-pagination-item-active');
            const currentPage = parseInt(activeEl?.textContent || '1', 10) || 1;
            const nextLi = paginationEl.querySelector('li.ant-pagination-next');
            const nextBtn = paginationEl.querySelector('.ant-pagination-next button, li.ant-pagination-next');
            const hasNext = Boolean(
                nextBtn &&
                !nextLi?.classList.contains('ant-pagination-disabled') &&
                !nextBtn.disabled &&
                nextLi?.getAttribute('aria-disabled') !== 'true'
            );
            const firstPageEl = paginationEl.querySelector('.ant-pagination-item-1');
            const totalHint = extractCleanText(paginationEl.querySelector('.ant-pagination-total-text'), false);
            return { currentPage, nextBtn, hasNext, firstPageEl, totalHint };
        }

        if (paginationEl.classList.contains('vxe-pager')) {
            const activeEl = paginationEl.querySelector('.vxe-pager--num-btn.is--active');
            const currentPage = parseInt(activeEl?.textContent || '1', 10) || 1;
            const nextBtn = paginationEl.querySelector('.vxe-pager--next-btn');
            const hasNext = Boolean(nextBtn && !nextBtn.disabled && !nextBtn.classList.contains('is--disabled'));
            const firstPageEl = Array.from(paginationEl.querySelectorAll('.vxe-pager--num-btn'))
                .find((el) => el.textContent.trim() === '1') || null;
            const totalHint = extractCleanText(paginationEl.querySelector('.vxe-pager--total'), false);
            return { currentPage, nextBtn, hasNext, firstPageEl, totalHint };
        }

        // Default: Element UI / Element Plus .el-pagination
        const activeEl = paginationEl.querySelector('.el-pager li.active, .el-pager li.is-active');
        let currentPage = parseInt(activeEl?.textContent || '', 10);
        if (!Number.isFinite(currentPage)) {
            const jumpInput = paginationEl.querySelector('.el-pagination__jump input');
            currentPage = parseInt(jumpInput?.value || '1', 10) || 1;
        }
        const nextBtn = paginationEl.querySelector('button.btn-next');
        const hasNext = Boolean(
            nextBtn &&
            !nextBtn.disabled &&
            !nextBtn.classList.contains('disabled') &&
            nextBtn.getAttribute('aria-disabled') !== 'true'
        );
        const firstPageEl = Array.from(paginationEl.querySelectorAll('.el-pager li.number'))
            .find((el) => el.textContent.trim() === '1') || null;
        const totalHint = extractCleanText(paginationEl.querySelector('.el-pagination__total'), false);

        return { currentPage, nextBtn, hasNext, firstPageEl, totalHint };
    }

    function buildTableSignature(extracted) {
        const rows = extracted.rows || [];
        if (rows.length === 0) {
            return 'EMPTY';
        }
        const pick = [rows[0], rows[1], rows[rows.length - 1]].filter(Boolean);
        return `${rows.length}|${pick.map((r) => r.join('\x1f')).join('\x1e')}`;
    }

    function isTableLoading(tableEl) {
        if (!tableEl) return false;
        const masks = tableEl.querySelectorAll('.el-loading-mask, .ant-spin-spinning, .vxe-loading');
        for (const m of masks) {
            if (isElementVisible(m)) return true;
        }
        return false;
    }

    async function waitForTableUpdate(tableInfo, paginationEl, prevSnap, timeoutMs = 15000, isCanceled = () => false) {
        const start = Date.now();
        let sawLoading = false;
        let settledSince = 0;

        while (Date.now() - start < timeoutMs) {
            if (isCanceled()) {
                return false;
            }
            await sleep(150);

            if (isTableLoading(tableInfo.element)) {
                sawLoading = true;
                settledSince = 0;
                continue;
            }

            const activePager = (paginationEl && paginationEl.isConnected)
                ? paginationEl
                : (findPagination(tableInfo.element) || paginationEl);
            const pState = getPaginationState(activePager);
            const curData = extractTable(tableInfo, { onlySelected: false, excludeActionCol: true });
            const curSig = buildTableSignature(curData);
            const pageChanged = pState.currentPage !== prevSnap.currentPage;
            const sigChanged = curSig !== prevSnap.signature;

            if (pageChanged && sigChanged) {
                await sleep(200);
                return true;
            }

            if (pageChanged || sawLoading) {
                if (!settledSince) {
                    settledSince = Date.now();
                } else if (Date.now() - settledSince >= 600) {
                    await sleep(200);
                    return true;
                }
            }
        }
        return false;
    }

    function makeDefaultFilename(suffix = '') {
        const rawTitle = (document.title || '表格数据').trim() || '表格数据';
        const now = new Date();
        const pad = (n) => String(n).padStart(2, '0');
        const ts = `${now.getFullYear()}${pad(now.getMonth() + 1)}${pad(now.getDate())}_${pad(now.getHours())}${pad(now.getMinutes())}${pad(now.getSeconds())}`;
        return `${rawTitle}${suffix ? '_' + suffix : ''}_${ts}.xlsx`;
    }

    async function exportAllPages(tableInfo, options = {}, callbacks = {}) {
        const isCanceled = callbacks.isCanceled || (() => false);
        const onProgress = callbacks.onProgress || (() => {});
        const onStatus = callbacks.onStatus || (() => {});

        let paginationEl = findPagination(tableInfo.element);
        if (!paginationEl) {
            const single = extractTable(tableInfo, options);
            if (single.rows.length === 0) {
                throw new Error('当前表格没有可导出的数据行');
            }
            const bytes = downloadXlsx(single.headers, single.rows, makeDefaultFilename('当前页'), document.title || 'Sheet1');
            return { headers: single.headers, rows: single.rows, pages: 1, bytes };
        }

        const refreshPager = () => {
            if (!paginationEl || !paginationEl.isConnected) {
                paginationEl = findPagination(tableInfo.element) || paginationEl;
            }
            return getPaginationState(paginationEl);
        };

        let state = refreshPager();
        if (!state.hasNext && state.currentPage <= 1) {
            const single = extractTable(tableInfo, options);
            if (single.rows.length === 0) {
                throw new Error('当前表格没有可导出的数据行');
            }
            const bytes = downloadXlsx(single.headers, single.rows, makeDefaultFilename('全部'), document.title || 'Sheet1');
            return { headers: single.headers, rows: single.rows, pages: 1, bytes };
        }

        // Navigate back to page 1 if starting mid-pagination
        if (state.currentPage > 1 && state.firstPageEl) {
            onStatus('正在回到第 1 页...');
            const cur = extractTable(tableInfo, { onlySelected: false, excludeActionCol: options.excludeActionCol });
            const snap = { currentPage: state.currentPage, signature: buildTableSignature(cur) };
            await sleep(250);
            state.firstPageEl.click();
            await waitForTableUpdate(tableInfo, paginationEl, snap, 15000, isCanceled);
            if (isCanceled()) {
                return { canceled: true, headers: [], rows: [], pages: 0 };
            }
        }

        const MAX_PAGES = 200;
        let finalHeaders = [];
        const allRows = [];
        let pageCount = 0;

        for (let page = 1; page <= MAX_PAGES; page++) {
            if (isCanceled()) {
                return { canceled: true, headers: finalHeaders, rows: allRows, pages: pageCount };
            }

            const pageData = extractTable(tableInfo, { ...options, onlySelected: false });
            if (page === 1) {
                finalHeaders = pageData.headers;
            }
            for (const row of pageData.rows) {
                allRows.push(row);
            }
            pageCount++;

            state = refreshPager();
            onProgress(page, allRows.length, state.totalHint);

            if (!state.hasNext || isCanceled()) {
                break;
            }

            const snap = { currentPage: state.currentPage, signature: buildTableSignature(pageData) };
            await sleep(350);
            if (isCanceled()) {
                return { canceled: true, headers: finalHeaders, rows: allRows, pages: pageCount };
            }

            state.nextBtn.click();
            const updated = await waitForTableUpdate(tableInfo, paginationEl, snap, 15000, isCanceled);
            if (isCanceled()) {
                return { canceled: true, headers: finalHeaders, rows: allRows, pages: pageCount };
            }
            if (!updated) {
                break;
            }
        }

        if (allRows.length === 0) {
            throw new Error('未能采集到任何表格数据');
        }

        const bytes = downloadXlsx(finalHeaders, allRows, makeDefaultFilename('全部'), document.title || 'Sheet1');
        return { headers: finalHeaders, rows: allRows, pages: pageCount, bytes };
    }

    // =========================================================================
    // Module D: Draggable, Collapsible Floating UI & SPA Lifecycle
    // =========================================================================

    function injectStyles() {
        if (document.getElementById(STYLE_ID)) {
            return;
        }
        const style = document.createElement('style');
        style.id = STYLE_ID;
        style.textContent = `
            #${ROOT_ID} {
                position: fixed;
                z-index: 2147483000;
                font-family: "Microsoft YaHei", -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, sans-serif;
                font-size: 13px;
                color: #1e293b;
                user-select: none;
                box-sizing: border-box;
            }
            #${ROOT_ID} * {
                box-sizing: border-box;
            }
            .tm-xlexp-pill {
                display: inline-flex;
                align-items: center;
                gap: 6px;
                padding: 8px 14px;
                border-radius: 999px;
                background: linear-gradient(135deg, #2563eb 0%, #3b82f6 100%);
                color: #ffffff;
                font-weight: 600;
                font-size: 13px;
                cursor: pointer;
                box-shadow: 0 6px 18px rgba(37, 99, 235, 0.35);
                border: 1px solid rgba(255, 255, 255, 0.25);
                transition: transform 0.15s ease, box-shadow 0.15s ease;
            }
            .tm-xlexp-pill:hover {
                transform: translateY(-1px);
                box-shadow: 0 8px 22px rgba(37, 99, 235, 0.45);
            }
            .tm-xlexp-card {
                width: 244px;
                background: #ffffff;
                border-radius: 10px;
                box-shadow: 0 10px 30px rgba(15, 23, 42, 0.18);
                border: 1px solid #e2e8f0;
                overflow: hidden;
            }
            .tm-xlexp-header {
                display: flex;
                align-items: center;
                justify-content: space-between;
                padding: 9px 11px;
                background: linear-gradient(135deg, #2563eb 0%, #3b82f6 100%);
                color: #ffffff;
                cursor: move;
            }
            .tm-xlexp-title {
                font-weight: 600;
                font-size: 13px;
                display: flex;
                align-items: center;
                gap: 5px;
            }
            .tm-xlexp-min-btn {
                background: rgba(255, 255, 255, 0.18);
                border: none;
                color: #ffffff;
                width: 22px;
                height: 22px;
                border-radius: 5px;
                cursor: pointer;
                font-size: 14px;
                line-height: 1;
                display: inline-flex;
                align-items: center;
                justify-content: center;
            }
            .tm-xlexp-min-btn:hover {
                background: rgba(255, 255, 255, 0.3);
            }
            .tm-xlexp-body {
                padding: 10px 11px;
                display: flex;
                flex-direction: column;
                gap: 8px;
            }
            .tm-xlexp-meta-row {
                display: flex;
                align-items: center;
                justify-content: space-between;
                font-size: 12px;
                color: #475569;
            }
            .tm-xlexp-badge {
                background: #eff6ff;
                color: #1d4ed8;
                border: 1px solid #bfdbfe;
                padding: 2px 8px;
                border-radius: 999px;
                font-weight: 600;
                font-size: 11px;
            }
            .tm-xlexp-select {
                width: 100%;
                padding: 5px 7px;
                border: 1px solid #cbd5e1;
                border-radius: 6px;
                font-size: 12px;
                color: #1e293b;
                background: #f8fafc;
                outline: none;
            }
            .tm-xlexp-btn {
                width: 100%;
                padding: 7px 10px;
                border-radius: 6px;
                border: 1px solid #cbd5e1;
                background: #ffffff;
                color: #1e293b;
                font-size: 12.5px;
                font-weight: 500;
                cursor: pointer;
                transition: background 0.15s ease, border-color 0.15s ease, opacity 0.15s ease;
                text-align: center;
            }
            .tm-xlexp-btn:hover:not(:disabled) {
                background: #f8fafc;
                border-color: #94a3b8;
            }
            .tm-xlexp-btn:disabled {
                opacity: 0.48;
                cursor: not-allowed;
            }
            .tm-xlexp-btn-primary {
                background: linear-gradient(135deg, #2563eb 0%, #3b82f6 100%);
                color: #ffffff;
                border-color: #2563eb;
                font-weight: 600;
            }
            .tm-xlexp-btn-primary:hover:not(:disabled) {
                background: linear-gradient(135deg, #1d4ed8 0%, #2563eb 100%);
                border-color: #1d4ed8;
            }
            .tm-xlexp-btn-selected {
                background: #ecfdf5;
                color: #047857;
                border-color: #6ee7b7;
                font-weight: 600;
            }
            .tm-xlexp-btn-selected:hover:not(:disabled) {
                background: #d1fae5;
                border-color: #34d399;
            }
            .tm-xlexp-btn-danger {
                background: #fef2f2;
                color: #b91c1c;
                border-color: #fca5a5;
                font-weight: 600;
            }
            .tm-xlexp-check {
                display: flex;
                align-items: center;
                gap: 6px;
                font-size: 12px;
                color: #475569;
                cursor: pointer;
                padding-top: 2px;
            }
            .tm-xlexp-check input {
                margin: 0;
                cursor: pointer;
            }
            .tm-xlexp-toast {
                font-size: 11.5px;
                padding: 5px 8px;
                border-radius: 5px;
                line-height: 1.4;
                word-break: break-word;
                display: none;
            }
            .tm-xlexp-toast.is-ok {
                display: block;
                background: #ecfdf5;
                color: #065f46;
                border: 1px solid #a7f3d0;
            }
            .tm-xlexp-toast.is-err {
                display: block;
                background: #fef2f2;
                color: #991b1b;
                border: 1px solid #fecaca;
            }
            .tm-xlexp-toast.is-info {
                display: block;
                background: #eff6ff;
                color: #1e40af;
                border: 1px solid #bfdbfe;
            }
            .tm-xlexp-highlight {
                outline: 2px solid #2563eb !important;
                outline-offset: 2px !important;
            }
        `;
        (document.head || document.documentElement).appendChild(style);
    }

    function loadSavedPosition() {
        try {
            const raw = localStorage.getItem(STORAGE_POS_KEY);
            if (!raw) return null;
            const parsed = JSON.parse(raw);
            if (typeof parsed.left === 'number' && typeof parsed.top === 'number') {
                return parsed;
            }
        } catch (_err) {
            // Ignore
        }
        return null;
    }

    function savePosition(left, top) {
        try {
            localStorage.setItem(STORAGE_POS_KEY, JSON.stringify({ left, top }));
        } catch (_err) {
            // Ignore
        }
    }

    function loadSavedOptions() {
        try {
            const raw = localStorage.getItem(STORAGE_OPTS_KEY);
            if (raw) {
                const parsed = JSON.parse(raw);
                return {
                    excludeActionCol: parsed.excludeActionCol !== false,
                    collapsed: Boolean(parsed.collapsed)
                };
            }
        } catch (_err) {
            // Ignore
        }
        return { excludeActionCol: true, collapsed: false };
    }

    function saveOptions(opts) {
        try {
            localStorage.setItem(STORAGE_OPTS_KEY, JSON.stringify(opts));
        } catch (_err) {
            // Ignore
        }
    }

    function clampPosition(left, top, el) {
        const w = el.offsetWidth || 244;
        const h = el.offsetHeight || 42;
        const maxLeft = Math.max(8, window.innerWidth - w - 8);
        const maxTop = Math.max(8, window.innerHeight - h - 8);
        return {
            left: Math.min(Math.max(8, left), maxLeft),
            top: Math.min(Math.max(8, top), maxTop)
        };
    }

    function initUI() {
        if (!document.body) {
            return;
        }
        injectStyles();

        const savedOpts = loadSavedOptions();
        const state = {
            tables: [],
            selectedIdx: 0,
            excludeActionCol: savedOpts.excludeActionCol,
            collapsed: savedOpts.collapsed,
            isExportingAll: false,
            cancelRequested: false
        };

        const root = document.createElement('div');
        root.id = ROOT_ID;
        root.style.display = 'none';

        const applyInitialPos = () => {
            const pos = loadSavedPosition();
            if (pos) {
                const clamped = clampPosition(pos.left, pos.top, root);
                root.style.left = `${clamped.left}px`;
                root.style.top = `${clamped.top}px`;
                root.style.right = 'auto';
                root.style.bottom = 'auto';
            } else {
                root.style.bottom = '24px';
                root.style.right = '98px';
            }
        };

        // Collapsed Pill
        const pill = document.createElement('div');
        pill.className = 'tm-xlexp-pill';
        pill.title = '展开表格导出面板 (Alt+Shift+E 直接导出当前页)';
        pill.innerHTML = '<span>📊</span><span>导出Excel</span>';

        // Expanded Card
        const card = document.createElement('div');
        card.className = 'tm-xlexp-card';

        const header = document.createElement('div');
        header.className = 'tm-xlexp-header';
        header.innerHTML = '<div class="tm-xlexp-title"><span>📊</span><span>表格导出 Excel</span></div>';

        const minBtn = document.createElement('button');
        minBtn.type = 'button';
        minBtn.className = 'tm-xlexp-min-btn';
        minBtn.textContent = '—';
        minBtn.title = '收起面板';
        header.appendChild(minBtn);

        const body = document.createElement('div');
        body.className = 'tm-xlexp-body';

        const metaRow = document.createElement('div');
        metaRow.className = 'tm-xlexp-meta-row';
        metaRow.innerHTML = '<span>当前识别表格</span>';
        const badge = document.createElement('span');
        badge.className = 'tm-xlexp-badge';
        badge.textContent = '0行 · 0列';
        metaRow.appendChild(badge);

        const tableSelect = document.createElement('select');
        tableSelect.className = 'tm-xlexp-select';
        tableSelect.style.display = 'none';

        const btnCurrent = document.createElement('button');
        btnCurrent.type = 'button';
        btnCurrent.className = 'tm-xlexp-btn tm-xlexp-btn-primary';
        btnCurrent.textContent = '导出当前页 (.xlsx)';
        btnCurrent.title = '快捷键: Alt+Shift+E';

        const btnSelected = document.createElement('button');
        btnSelected.type = 'button';
        btnSelected.className = 'tm-xlexp-btn';
        btnSelected.textContent = '导出已勾选 (0)';
        btnSelected.disabled = true;

        const btnAll = document.createElement('button');
        btnAll.type = 'button';
        btnAll.className = 'tm-xlexp-btn';
        btnAll.textContent = '翻页导出全部';

        const checkLabel = document.createElement('label');
        checkLabel.className = 'tm-xlexp-check';
        const chkSkipAction = document.createElement('input');
        chkSkipAction.type = 'checkbox';
        chkSkipAction.checked = state.excludeActionCol;
        const chkText = document.createElement('span');
        chkText.textContent = '跳过“操作”列';
        checkLabel.appendChild(chkSkipAction);
        checkLabel.appendChild(chkText);

        const toast = document.createElement('div');
        toast.className = 'tm-xlexp-toast';

        body.append(metaRow, tableSelect, btnCurrent, btnSelected, btnAll, checkLabel, toast);
        card.append(header, body);
        root.append(pill, card);
        document.body.appendChild(root);

        let toastTimer = null;
        const showToast = (msg, kind = 'ok', autoHideMs = 4500) => {
            if (toastTimer) {
                clearTimeout(toastTimer);
                toastTimer = null;
            }
            toast.textContent = msg;
            toast.className = `tm-xlexp-toast is-${kind}`;
            if (autoHideMs > 0) {
                toastTimer = setTimeout(() => {
                    toast.className = 'tm-xlexp-toast';
                }, autoHideMs);
            }
        };

        const syncModeView = () => {
            pill.style.display = state.collapsed ? 'inline-flex' : 'none';
            card.style.display = state.collapsed ? 'none' : 'block';
        };

        const getActiveTable = () => {
            if (state.tables.length === 0) return null;
            if (state.selectedIdx >= state.tables.length) {
                state.selectedIdx = 0;
            }
            return state.tables[state.selectedIdx];
        };

        const updateTableUI = () => {
            state.tables = findVisibleTables();
            if (state.tables.length === 0) {
                root.style.display = 'none';
                return;
            }

            const wasHidden = root.style.display === 'none';
            root.style.display = 'block';
            if (wasHidden) {
                applyInitialPos();
            }

            if (state.selectedIdx >= state.tables.length) {
                state.selectedIdx = 0;
            }

            // Populate table dropdown when >1 table
            if (state.tables.length > 1) {
                tableSelect.style.display = 'block';
                tableSelect.innerHTML = '';
                state.tables.forEach((t, idx) => {
                    const opt = document.createElement('option');
                    opt.value = String(idx);
                    opt.textContent = t.label;
                    if (idx === state.selectedIdx) opt.selected = true;
                    tableSelect.appendChild(opt);
                });
            } else {
                tableSelect.style.display = 'none';
            }

            const active = getActiveTable();
            const probe = extractTable(active, {
                onlySelected: false,
                excludeActionCol: state.excludeActionCol
            });
            badge.textContent = `${probe.totalRows}行 · ${probe.headers.length}列`;

            btnSelected.textContent = `导出已勾选 (${probe.selectedCount})`;
            btnSelected.disabled = probe.selectedCount === 0 || state.isExportingAll;
            if (probe.selectedCount > 0) {
                btnSelected.className = 'tm-xlexp-btn tm-xlexp-btn-selected';
            } else {
                btnSelected.className = 'tm-xlexp-btn';
            }

            const pager = findPagination(active.element);
            const pState = getPaginationState(pager);
            const canMultiPage = Boolean(pager && (pState.hasNext || pState.currentPage > 1));
            if (!state.isExportingAll) {
                btnAll.textContent = canMultiPage ? '翻页导出全部' : '导出全部 (当前1页)';
                btnAll.className = 'tm-xlexp-btn';
            }
            btnCurrent.disabled = state.isExportingAll;
        };

        const runCurrentExport = (onlySelected) => {
            const active = getActiveTable();
            if (!active) {
                showToast('未检测到可导出的表格', 'err');
                return;
            }
            try {
                const res = extractTable(active, {
                    onlySelected,
                    excludeActionCol: state.excludeActionCol
                });
                if (res.rows.length === 0) {
                    showToast(onlySelected ? '请先勾选要导出的行' : '当前表格没有数据行', 'err');
                    return;
                }
                const suffix = onlySelected ? '已勾选' : '当前页';
                downloadXlsx(res.headers, res.rows, makeDefaultFilename(suffix), document.title || 'Sheet1');
                showToast(`✓ 已导出 ${res.rows.length} 条数据`, 'ok');
            } catch (err) {
                showToast(`导出失败: ${err.message || err}`, 'err', 7000);
            }
        };

        const runAllPagesExport = async () => {
            if (state.isExportingAll) {
                state.cancelRequested = true;
                btnAll.textContent = '正在停止...';
                btnAll.disabled = true;
                return;
            }
            const active = getActiveTable();
            if (!active) {
                showToast('未检测到可导出的表格', 'err');
                return;
            }

            state.isExportingAll = true;
            state.cancelRequested = false;
            btnCurrent.disabled = true;
            btnSelected.disabled = true;
            btnAll.className = 'tm-xlexp-btn tm-xlexp-btn-danger';
            btnAll.textContent = '停止采集';
            showToast('正在准备采集数据...', 'info', 0);

            try {
                const result = await exportAllPages(
                    active,
                    { excludeActionCol: state.excludeActionCol },
                    {
                        isCanceled: () => state.cancelRequested,
                        onStatus: (msg) => showToast(msg, 'info', 0),
                        onProgress: (page, count, totalHint) => {
                            const hint = totalHint ? ` (${totalHint})` : '';
                            showToast(`已采集第 ${page} 页，累计 ${count} 条${hint}`, 'info', 0);
                        }
                    }
                );
                if (result.canceled) {
                    showToast('已停止翻页采集', 'info', 4000);
                } else {
                    showToast(`✓ 共导出 ${result.pages} 页、${result.rows.length} 条数据`, 'ok', 6000);
                }
            } catch (err) {
                showToast(`导出失败: ${err.message || err}`, 'err', 7000);
            } finally {
                state.isExportingAll = false;
                state.cancelRequested = false;
                btnAll.disabled = false;
                updateTableUI();
            }
        };

        // Dragging support via card header (or pill long-drag)
        let dragState = null;
        const startDrag = (e) => {
            if (e.button !== 0 || e.target === minBtn) {
                return;
            }
            const rect = root.getBoundingClientRect();
            dragState = {
                startX: e.clientX,
                startY: e.clientY,
                origLeft: rect.left,
                origTop: rect.top,
                moved: false
            };
        };

        header.addEventListener('mousedown', startDrag);
        pill.addEventListener('mousedown', startDrag);

        window.addEventListener('mousemove', (e) => {
            if (!dragState) return;
            const dx = e.clientX - dragState.startX;
            const dy = e.clientY - dragState.startY;
            if (!dragState.moved && Math.hypot(dx, dy) < 4) {
                return;
            }
            dragState.moved = true;
            const clamped = clampPosition(dragState.origLeft + dx, dragState.origTop + dy, root);
            root.style.left = `${clamped.left}px`;
            root.style.top = `${clamped.top}px`;
            root.style.right = 'auto';
            root.style.bottom = 'auto';
        });

        window.addEventListener('mouseup', () => {
            if (!dragState) return;
            if (dragState.moved) {
                const rect = root.getBoundingClientRect();
                savePosition(rect.left, rect.top);
                root.dataset.justDragged = '1';
                setTimeout(() => { delete root.dataset.justDragged; }, 60);
            }
            dragState = null;
        });

        pill.addEventListener('click', () => {
            if (root.dataset.justDragged) return;
            state.collapsed = false;
            saveOptions({ excludeActionCol: state.excludeActionCol, collapsed: state.collapsed });
            syncModeView();
        });

        minBtn.addEventListener('click', () => {
            state.collapsed = true;
            saveOptions({ excludeActionCol: state.excludeActionCol, collapsed: state.collapsed });
            syncModeView();
        });

        tableSelect.addEventListener('change', () => {
            state.selectedIdx = parseInt(tableSelect.value, 10) || 0;
            const active = getActiveTable();
            if (active && active.element) {
                active.element.classList.add('tm-xlexp-highlight');
                active.element.scrollIntoView({ behavior: 'smooth', block: 'center' });
                setTimeout(() => active.element.classList.remove('tm-xlexp-highlight'), 1400);
            }
            updateTableUI();
        });

        chkSkipAction.addEventListener('change', () => {
            state.excludeActionCol = chkSkipAction.checked;
            saveOptions({ excludeActionCol: state.excludeActionCol, collapsed: state.collapsed });
            updateTableUI();
        });

        btnCurrent.addEventListener('click', () => runCurrentExport(false));
        btnSelected.addEventListener('click', () => runCurrentExport(true));
        btnAll.addEventListener('click', () => runAllPagesExport());

        // Keyboard shortcut: Alt + Shift + E
        window.addEventListener('keydown', (e) => {
            if (e.altKey && e.shiftKey && !e.ctrlKey && !e.metaKey && e.key.toLowerCase() === 'e') {
                if (state.tables.length > 0 && !state.isExportingAll) {
                    e.preventDefault();
                    runCurrentExport(false);
                }
            }
        });

        // Debounced SPA & DOM observation
        let refreshTimer = null;
        const scheduleRefresh = () => {
            if (state.isExportingAll) return;
            if (refreshTimer) clearTimeout(refreshTimer);
            refreshTimer = setTimeout(() => {
                updateTableUI();
            }, 300);
        };

        const observer = new MutationObserver((mutations) => {
            for (const m of mutations) {
                if (root.contains(m.target)) continue;
                scheduleRefresh();
                break;
            }
        });
        observer.observe(document.body, {
            childList: true,
            subtree: true,
            attributes: true,
            attributeFilter: ['class', 'style']
        });

        const wrapHistory = (method) => {
            const orig = history[method];
            if (typeof orig !== 'function') return;
            history[method] = function (...args) {
                const ret = orig.apply(this, args);
                scheduleRefresh();
                return ret;
            };
        };
        wrapHistory('pushState');
        wrapHistory('replaceState');
        window.addEventListener('popstate', scheduleRefresh);
        window.addEventListener('hashchange', scheduleRefresh);
        window.addEventListener('resize', () => {
            if (root.style.display !== 'none' && root.style.left) {
                const rect = root.getBoundingClientRect();
                const clamped = clampPosition(rect.left, rect.top, root);
                root.style.left = `${clamped.left}px`;
                root.style.top = `${clamped.top}px`;
            }
        });

        syncModeView();
        updateTableUI();
        setTimeout(updateTableUI, 900);
    }

    if (typeof window.__TM_EXPORT_TEST_HOOK__ === 'function') {
        window.__TM_EXPORT_TEST_HOOK__({
            crc32,
            createZip,
            escapeXml,
            colToLetter,
            calcDisplayWidth,
            shouldWriteAsNumber,
            buildXlsxUint8Array,
            downloadXlsx,
            extractCleanText,
            resolveHeaderGrid,
            recoverTruncatedText,
            findVisibleTables,
            extractElTable,
            extractTable,
            findPagination,
            getPaginationState,
            exportAllPages
        });
    }

    if (document.readyState === 'loading') {
        document.addEventListener('DOMContentLoaded', initUI, { once: true });
    } else {
        initUI();
    }
})();
