import fs from 'node:fs';
import path from 'node:path';
import vm from 'node:vm';
import assert from 'node:assert/strict';
import { fileURLToPath } from 'node:url';

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const REPO_ROOT = path.resolve(__dirname, '..');
const SCRIPT_PATH = path.join(REPO_ROOT, '95306-table-export-excel.user.js');
const CHANGELOG_PATH = path.join(REPO_ROOT, 'CHANGELOG.md');
const EXPECTED_RAW_URL = 'https://raw.githubusercontent.com/watereryu/95306-excel-exporter/main/95306-table-export-excel.user.js';

// ============================================================================
// 1. Userscript Metadata & Changelog Consistency Checks
// ============================================================================

function verifyMetadata() {
    const code = fs.readFileSync(SCRIPT_PATH, 'utf8');
    assert.ok(code.includes('// ==UserScript=='), 'Missing ==UserScript== header');
    assert.ok(code.includes('// ==/UserScript=='), 'Missing ==/UserScript== footer');

    const versionMatch = code.match(/^\/\/\s*@version\s+([^\s]+)/m);
    assert.ok(versionMatch, 'Missing @version in UserScript metadata');
    const version = versionMatch[1].trim();
    assert.match(version, /^\d+\.\d+\.\d+$/, `Invalid SemVer @version: ${version}`);

    const updateMatch = code.match(/^\/\/\s*@updateURL\s+([^\s]+)/m);
    const downloadMatch = code.match(/^\/\/\s*@downloadURL\s+([^\s]+)/m);
    assert.ok(updateMatch && updateMatch[1] === EXPECTED_RAW_URL, '@updateURL mismatch');
    assert.ok(downloadMatch && downloadMatch[1] === EXPECTED_RAW_URL, '@downloadURL mismatch');

    const changelog = fs.readFileSync(CHANGELOG_PATH, 'utf8');
    const topChangelogMatch = changelog.match(/^## \[(\d+\.\d+\.\d+)\]/m);
    assert.ok(topChangelogMatch, 'Missing ## [X.Y.Z] heading in CHANGELOG.md');
    assert.equal(
        topChangelogMatch[1],
        version,
        `Top CHANGELOG.md version (${topChangelogMatch[1]}) must match @version (${version})`
    );
    return code;
}

// ============================================================================
// 2. Pure-JS ZIP & OOXML Structural Validator (Zero Dependencies)
// ============================================================================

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

function calcCrc32(bytes) {
    let crc = 0xFFFFFFFF;
    for (let i = 0; i < bytes.length; i++) {
        crc = CRC_TABLE[(crc ^ bytes[i]) & 0xFF] ^ (crc >>> 8);
    }
    return (crc ^ 0xFFFFFFFF) >>> 0;
}

function parseAndValidateZip(bytes) {
    assert.ok(bytes instanceof Uint8Array, 'Expected Uint8Array');
    assert.ok(bytes.length >= 22, 'ZIP buffer too small');

    const dv = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
    const decoder = new TextDecoder('utf-8');

    // Locate End of Central Directory (0x06054b50)
    let eocdOffset = -1;
    for (let i = bytes.length - 22; i >= Math.max(0, bytes.length - 65557); i--) {
        if (dv.getUint32(i, true) === 0x06054B50) {
            eocdOffset = i;
            break;
        }
    }
    assert.ok(eocdOffset >= 0, 'Missing ZIP EOCD signature');

    const totalEntriesDisk = dv.getUint16(eocdOffset + 8, true);
    const totalEntries = dv.getUint16(eocdOffset + 10, true);
    const cdSize = dv.getUint32(eocdOffset + 12, true);
    const cdOffset = dv.getUint32(eocdOffset + 16, true);
    assert.equal(totalEntriesDisk, totalEntries, 'Disk entries mismatch');
    assert.ok(cdOffset + cdSize <= eocdOffset, 'Central directory overflows EOCD');

    const entries = new Map();
    let ptr = cdOffset;
    for (let i = 0; i < totalEntries; i++) {
        assert.equal(dv.getUint32(ptr, true), 0x02014B50, `Invalid CD header at ${ptr}`);
        const method = dv.getUint16(ptr + 10, true);
        const cdCrc = dv.getUint32(ptr + 16, true);
        const compSize = dv.getUint32(ptr + 20, true);
        const uncompSize = dv.getUint32(ptr + 24, true);
        const nameLen = dv.getUint16(ptr + 28, true);
        const extraLen = dv.getUint16(ptr + 30, true);
        const commentLen = dv.getUint16(ptr + 32, true);
        const localOffset = dv.getUint32(ptr + 42, true);

        const name = decoder.decode(bytes.subarray(ptr + 46, ptr + 46 + nameLen));
        ptr += 46 + nameLen + extraLen + commentLen;

        // Validate Local File Header
        assert.equal(dv.getUint32(localOffset, true), 0x04034B50, `Invalid local header for ${name}`);
        const lMethod = dv.getUint16(localOffset + 8, true);
        const lCrc = dv.getUint32(localOffset + 14, true);
        const lCompSize = dv.getUint32(localOffset + 18, true);
        const lUncompSize = dv.getUint32(localOffset + 22, true);
        const lNameLen = dv.getUint16(localOffset + 26, true);
        const lExtraLen = dv.getUint16(localOffset + 28, true);

        assert.equal(method, 0, `Expected Store compression (0) for ${name}`);
        assert.equal(lMethod, method, `Compression mismatch for ${name}`);
        assert.equal(lCompSize, compSize, `Compressed size mismatch for ${name}`);
        assert.equal(lUncompSize, uncompSize, `Uncompressed size mismatch for ${name}`);
        assert.equal(lCrc, cdCrc, `Header CRC mismatch for ${name}`);

        const dataStart = localOffset + 30 + lNameLen + lExtraLen;
        const payload = bytes.subarray(dataStart, dataStart + compSize);
        assert.equal(payload.length, uncompSize, `Payload length mismatch for ${name}`);

        const actualCrc = calcCrc32(payload);
        assert.equal(actualCrc, cdCrc, `CRC-32 verification failed for ${name}`);

        entries.set(name, decoder.decode(payload));
    }

    assert.equal(ptr, cdOffset + cdSize, 'Central directory size mismatch');

    const requiredEntries = [
        '[Content_Types].xml',
        '_rels/.rels',
        'xl/workbook.xml',
        'xl/_rels/workbook.xml.rels',
        'xl/styles.xml',
        'xl/worksheets/sheet1.xml'
    ];
    for (const req of requiredEntries) {
        assert.ok(entries.has(req), `Missing required OOXML entry: ${req}`);
    }
    return entries;
}

// ============================================================================
// 3. Lightweight DOM Mock for Node.js Verification
// ============================================================================

class MockClassList {
    constructor(el) {
        this.el = el;
    }
    _tokens() {
        return String(this.el._className || '').trim().split(/\s+/).filter(Boolean);
    }
    contains(cls) {
        return this._tokens().includes(cls);
    }
    add(...classes) {
        const set = new Set(this._tokens());
        for (const c of classes) if (c) set.add(c);
        this.el._className = Array.from(set).join(' ');
    }
    remove(...classes) {
        const rem = new Set(classes);
        this.el._className = this._tokens().filter((c) => !rem.has(c)).join(' ');
    }
}

class MockTextNode {
    constructor(text) {
        this.nodeType = 3;
        this.nodeValue = String(text);
        this.parentElement = null;
    }
    get textContent() {
        return this.nodeValue;
    }
}

class MockElement {
    constructor(tagName, ownerDocument) {
        this.nodeType = 1;
        this.tagName = tagName.toUpperCase();
        this.ownerDocument = ownerDocument;
        this.id = '';
        this._className = '';
        this.classList = new MockClassList(this);
        this.attributes = new Map();
        this.style = {};
        this.dataset = {};
        this.childNodes = [];
        this.parentElement = null;
        this.hidden = false;
        this.disabled = false;
        this.checked = false;
        this.value = '';
        this.listeners = new Map();
        this._rect = { width: 800, height: 300, left: 0, top: 0 };
        this._visible = true;
    }
    get className() {
        return this._className;
    }
    set className(val) {
        this._className = String(val || '');
    }
    get children() {
        return this.childNodes.filter((n) => n.nodeType === 1);
    }
    get isConnected() {
        let p = this;
        while (p) {
            if (p === this.ownerDocument.documentElement) return true;
            p = p.parentElement;
        }
        return false;
    }
    getAttribute(name) {
        if (name === 'id') return this.id || null;
        if (name === 'class') return this._className || null;
        return this.attributes.has(name) ? this.attributes.get(name) : null;
    }
    setAttribute(name, val) {
        const s = String(val);
        if (name === 'id') this.id = s;
        else if (name === 'class') this._className = s;
        else this.attributes.set(name, s);
    }
    appendChild(node) {
        if (node.parentElement) {
            const idx = node.parentElement.childNodes.indexOf(node);
            if (idx >= 0) node.parentElement.childNodes.splice(idx, 1);
        }
        node.parentElement = this;
        this.childNodes.push(node);
        return node;
    }
    append(...nodes) {
        for (const n of nodes) {
            if (typeof n === 'string') {
                this.appendChild(new MockTextNode(n));
            } else {
                this.appendChild(n);
            }
        }
    }
    remove() {
        if (this.parentElement) {
            const idx = this.parentElement.childNodes.indexOf(this);
            if (idx >= 0) this.parentElement.childNodes.splice(idx, 1);
            this.parentElement = null;
        }
    }
    set textContent(val) {
        this.childNodes = [];
        if (val !== undefined && val !== null && String(val) !== '') {
            this.appendChild(new MockTextNode(String(val)));
        }
    }
    get textContent() {
        return this.childNodes.map((c) => c.textContent).join('');
    }
    set innerHTML(html) {
        this.childNodes = [];
        if (!html) return;
        const stripped = String(html).replace(/<[^>]+>/g, ' ').replace(/\s+/g, ' ').trim();
        if (stripped) {
            this.appendChild(new MockTextNode(stripped));
        }
    }
    get innerHTML() {
        return this.textContent;
    }
    getBoundingClientRect() {
        return this._rect;
    }
    addEventListener(type, fn) {
        if (!this.listeners.has(type)) this.listeners.set(type, []);
        this.listeners.get(type).push(fn);
    }
    click() {
        const fns = this.listeners.get('click') || [];
        for (const fn of fns) {
            fn({ target: this, currentTarget: this, preventDefault() {} });
        }
    }
    scrollIntoView() {}
    matches(selector) {
        return matchSingleSelectorChain(this, selector);
    }
    closest(selectorGroup) {
        const selectors = splitSelectorGroup(selectorGroup);
        let curr = this;
        while (curr && curr.nodeType === 1) {
            for (const sel of selectors) {
                if (matchSingleSelectorChain(curr, sel)) return curr;
            }
            curr = curr.parentElement;
        }
        return null;
    }
    querySelectorAll(selectorGroup) {
        const selectors = splitSelectorGroup(selectorGroup);
        const results = [];
        const seen = new Set();

        const visit = (node) => {
            for (const child of node.children) {
                for (const sel of selectors) {
                    if (matchSelectorChainRelative(child, sel, this)) {
                        if (!seen.has(child)) {
                            seen.add(child);
                            results.push(child);
                        }
                        break;
                    }
                }
                visit(child);
            }
        };
        visit(this);
        return results;
    }
    querySelector(selectorGroup) {
        return this.querySelectorAll(selectorGroup)[0] || null;
    }
}

function splitSelectorGroup(group) {
    return String(group).split(',').map((s) => s.trim()).filter(Boolean);
}

function matchCompound(el, compound, scopeEl = null) {
    if (!el || el.nodeType !== 1) return false;
    if (compound === ':scope') return el === scopeEl;
    if (compound === '*') return true;

    let rest = compound;

    const notParts = [];
    rest = rest.replace(/:not\(([^)]+)\)/g, (_, inner) => {
        notParts.push(inner.trim());
        return '';
    });

    const requireChecked = rest.includes(':checked');
    rest = rest.replace(/:checked/g, '');

    const attrs = [];
    rest = rest.replace(/\[([^\]]+)\]/g, (_, inner) => {
        attrs.push(inner.trim());
        return '';
    });

    const tagMatch = rest.match(/^[a-zA-Z][a-zA-Z0-9-]*/);
    if (tagMatch) {
        if (el.tagName !== tagMatch[0].toUpperCase()) return false;
        rest = rest.slice(tagMatch[0].length);
    }

    const idMatches = rest.match(/#[a-zA-Z0-9_-]+/g) || [];
    for (const m of idMatches) {
        if (el.id !== m.slice(1)) return false;
    }

    const clsMatches = rest.match(/\.[a-zA-Z0-9_-]+/g) || [];
    for (const m of clsMatches) {
        if (!el.classList.contains(m.slice(1))) return false;
    }

    if (requireChecked && !el.checked) return false;

    for (const a of attrs) {
        const eqIdx = a.indexOf('=');
        if (eqIdx === -1) {
            if (el.getAttribute(a) === null) return false;
        } else {
            const k = a.slice(0, eqIdx).trim();
            const v = a.slice(eqIdx + 1).trim().replace(/^["']|["']$/g, '');
            if (el.getAttribute(k) !== v) return false;
        }
    }

    for (const neg of notParts) {
        if (matchCompound(el, neg, scopeEl)) return false;
    }
    return true;
}

function tokenizeChain(sel) {
    const tokens = [];
    const re = /\s*>\s*|\s+|[^\s>]+/g;
    let m;
    while ((m = re.exec(sel.trim())) !== null) {
        const t = m[0].trim();
        if (t === '>') tokens.push('>');
        else if (m[0].trim() === '') tokens.push(' ');
        else tokens.push(t);
    }
    return tokens;
}

function matchTokensBackwards(el, tokens, idx, scopeEl) {
    if (idx < 0) return true;
    const tok = tokens[idx];
    if (!matchCompound(el, tok, scopeEl)) return false;
    if (idx === 0) return true;

    const comb = tokens[idx - 1];
    if (comb === '>') {
        if (!el.parentElement) return false;
        return matchTokensBackwards(el.parentElement, tokens, idx - 2, scopeEl);
    }
    if (comb === ' ') {
        let p = el.parentElement;
        while (p) {
            if (matchTokensBackwards(p, tokens, idx - 2, scopeEl)) return true;
            p = p.parentElement;
        }
        return false;
    }
    return false;
}

function matchSingleSelectorChain(el, sel) {
    const tokens = tokenizeChain(sel);
    if (tokens.length === 0) return false;
    return matchTokensBackwards(el, tokens, tokens.length - 1, null);
}

function matchSelectorChainRelative(el, sel, scopeEl) {
    const tokens = tokenizeChain(sel);
    if (tokens.length === 0) return false;
    return matchTokensBackwards(el, tokens, tokens.length - 1, scopeEl);
}

function createMockEnvironment() {
    const downloads = [];
    const blobStore = new Map();
    let blobSeq = 0;

    const doc = {
        title: '中国铁路95306网',
        readyState: 'complete',
        documentElement: null,
        head: null,
        body: null,
        createElement(tag) {
            const el = new MockElement(tag, doc);
            if (tag.toLowerCase() === 'a') {
                el.click = () => {
                    const bytes = blobStore.get(el.href);
                    downloads.push({ filename: el.download, bytes });
                };
            }
            return el;
        },
        getElementById(id) {
            return doc.documentElement.querySelector(`#${id}`);
        },
        querySelector(sel) {
            return doc.documentElement.querySelector(sel);
        },
        querySelectorAll(sel) {
            return doc.documentElement.querySelectorAll(sel);
        },
        addEventListener() {}
    };

    const htmlEl = new MockElement('html', doc);
    doc.documentElement = htmlEl;
    doc.head = new MockElement('head', doc);
    doc.body = new MockElement('body', doc);
    htmlEl.appendChild(doc.head);
    htmlEl.appendChild(doc.body);

    const el = (tag, cls = '', attrs = {}, children = []) => {
        const node = doc.createElement(tag);
        if (cls) node.className = cls;
        for (const [k, v] of Object.entries(attrs)) {
            if (k === 'text') node.textContent = v;
            else if (k === 'checked') node.checked = Boolean(v);
            else if (k === 'disabled') node.disabled = Boolean(v);
            else if (k === 'style') Object.assign(node.style, v);
            else node.setAttribute(k, v);
        }
        for (const c of children) {
            node.appendChild(typeof c === 'string' ? new MockTextNode(c) : c);
        }
        return node;
    };

    const PAGE1_DATA = [
        {
            seq: 1,
            waybill: 'BCRZG0000143',
            shipperFull: '北京全国棉花交易市场集团有限公司',
            shipperShort: '北京全国棉花交易市...',
            origin: '巴楚',
            carNo: '3408700',
            goods: '皮棉 & <测试> "双引号" \'单引号\'\x0b',
            dest: '岳阳北',
            status: '已制单',
            receiverPersonFull: '张三丰（13800138000）- 乌鲁木齐代理',
            receiverPersonShort: '张三丰（1380...',
            consigneeFull: '湖南省银华棉麻产业集团股份公司',
            consigneeShort: '湖南省银华棉麻产业...',
            loadTime: '2026-12-15 09:20:00',
            idCard: '650102199001011234',
            checked: true
        },
        {
            seq: 2,
            waybill: 'BCRZH0000295',
            shipperFull: '北京全国棉花交易市场集团有限公司',
            shipperShort: '北京全国棉花交易市...',
            origin: '巴楚',
            carNo: '0048700',
            goods: '皮棉',
            dest: '岳阳北',
            status: '已到达',
            receiverPersonFull: '未设置',
            receiverPersonShort: '未设置',
            consigneeFull: '湖南省银华棉麻产业集团股份公司',
            consigneeShort: '湖南省银华棉麻产业...',
            loadTime: '2026-12-15 11:05:00',
            idCard: '430102198812120088',
            checked: false
        },
        {
            seq: 3,
            waybill: 'BCRZX0003593',
            shipperFull: '新疆新铁中纺物流有限公司',
            shipperShort: '新疆新铁中纺物流有...',
            origin: '巴楚',
            carNo: '3462229',
            goods: '皮棉',
            dest: '临澧西',
            status: '已发车',
            receiverPersonFull: '未设置',
            receiverPersonShort: '未设置',
            consigneeFull: '湖南银华综合开发有限公司',
            consigneeShort: '湖南银华综合开发有...',
            loadTime: '2026-12-16 08:40:00',
            idCard: '653101199506064321',
            checked: true
        }
    ];

    const PAGE2_DATA = [
        {
            seq: 4,
            waybill: 'BCRZX0003594',
            shipperFull: '新疆新铁中纺物流有限公司',
            shipperShort: '新疆新铁中纺物流有...',
            origin: '巴楚',
            carNo: '3467883',
            goods: '皮棉',
            dest: '临澧西',
            status: '已发车',
            receiverPersonFull: '李四',
            receiverPersonShort: '李四',
            consigneeFull: '湖南省银华棉麻产业集团股份公司',
            consigneeShort: '湖南省银华棉麻产业...',
            loadTime: '2026-12-16 14:10:00',
            idCard: '110101199203037766',
            checked: false
        },
        {
            seq: 5,
            waybill: 'BCRZJ0000118',
            shipperFull: '北京全国棉花交易市场集团有限公司',
            shipperShort: '北京全国棉花交易市...',
            origin: '巴楚',
            carNo: '3814302',
            goods: '皮棉',
            dest: '赣州东',
            status: '已发车',
            receiverPersonFull: '未设置',
            receiverPersonShort: '未设置',
            consigneeFull: '湖南银华综合开发有限公司',
            consigneeShort: '湖南银华综合开发有...',
            loadTime: '2026-12-16 16:55:00',
            idCard: '36070219850505991X',
            checked: false
        }
    ];

    const elTable = el('div', 'el-table');
    const headerWrapper = el('div', 'el-table__header-wrapper');
    const bodyWrapper = el('div', 'el-table__body-wrapper');
    const fixedRightWrapper = el('div', 'el-table__fixed-right');
    const loadingMask = el('div', 'el-loading-mask', { style: { display: 'none' } });
    loadingMask._visible = false;

    const headerRow = el('tr', '', {}, [
        el('th', 'el-table_1_column_1 el-table-column--selection', {}, [
            el('div', 'cell', {}, [
                el('label', 'el-checkbox', {}, [el('input', '', { type: 'checkbox' })])
            ])
        ]),
        el('th', 'el-table_1_column_2', {}, [el('div', 'cell', { text: '序号' })]),
        el('th', 'el-table_1_column_3 is-sortable', {}, [
            el('div', 'cell', {}, [
                '运单号',
                el('span', 'caret-wrapper', {}, [el('i', 'sort-caret ascending', { text: '▲' }), el('i', 'sort-caret descending', { text: '▼' })])
            ])
        ]),
        el('th', 'el-table_1_column_4', {}, [el('div', 'cell', { text: '托运人' })]),
        el('th', 'el-table_1_column_5', {}, [el('div', 'cell', { text: '发站' })]),
        el('th', 'el-table_1_column_6', {}, [el('div', 'cell', { text: '车号' })]),
        el('th', 'el-table_1_column_7', {}, [el('div', 'cell', { text: '货物名称' })]),
        el('th', 'el-table_1_column_8', {}, [el('div', 'cell', { text: '到站' })]),
        el('th', 'el-table_1_column_9', {}, [el('div', 'cell', { text: '运单状态' })]),
        el('th', 'el-table_1_column_10', {}, [el('div', 'cell', { text: '领货人' })]),
        el('th', 'el-table_1_column_11', {}, [el('div', 'cell', { text: '收货人' })]),
        el('th', 'el-table_1_column_12 is-hidden', {}, [el('div', 'cell', { text: '装车时间' })]),
        el('th', 'el-table_1_column_13', {}, [el('div', 'cell', { text: '身份证号' })]),
        el('th', 'el-table_1_column_14 is-hidden', {}, [el('div', 'cell', { text: '操作' })]),
        el('th', 'gutter')
    ]);
    headerWrapper.appendChild(el('table', '', {}, [el('thead', '', {}, [headerRow])]));

    const mainTbody = el('tbody');
    bodyWrapper.appendChild(el('table', '', {}, [mainTbody]));

    const fixedRightTbody = el('tbody');
    fixedRightWrapper.appendChild(el('div', 'el-table__fixed-body-wrapper', {}, [
        el('table', '', {}, [fixedRightTbody])
    ]));

    elTable.append(headerWrapper, bodyWrapper, fixedRightWrapper, loadingMask);

    const vueCols = [
        { id: 'el-table_1_column_1', type: 'selection', label: '' },
        { id: 'el-table_1_column_2', type: 'default', label: '序号', property: 'seq' },
        { id: 'el-table_1_column_3', type: 'default', label: '运单号', property: 'waybill' },
        { id: 'el-table_1_column_4', type: 'default', label: '托运人' }, // Intentionally omits property
        { id: 'el-table_1_column_5', type: 'default', label: '发站', property: 'origin' },
        { id: 'el-table_1_column_6', type: 'default', label: '车号', property: 'carNo' },
        { id: 'el-table_1_column_7', type: 'default', label: '货物名称', property: 'goods' },
        { id: 'el-table_1_column_8', type: 'default', label: '到站', property: 'dest' },
        { id: 'el-table_1_column_9', type: 'default', label: '运单状态', property: 'status' },
        { id: 'el-table_1_column_10', type: 'default', label: '领货人', property: 'receiverPersonShort' },
        { id: 'el-table_1_column_11', type: 'default', label: '收货人', property: 'consigneeShort' },
        { id: 'el-table_1_column_12', type: 'default', label: '装车时间', property: 'loadTime' },
        { id: 'el-table_1_column_13', type: 'default', label: '身份证号', property: 'idCard' },
        { id: 'el-table_1_column_14', type: 'default', label: '操作' }
    ];

    elTable.__vue__ = {
        tableData: [],
        store: {
            states: {
                columns: vueCols,
                data: [],
                selection: []
            }
        }
    };

    function renderRows(dataset) {
        mainTbody.childNodes = [];
        fixedRightTbody.childNodes = [];
        elTable.__vue__.tableData = dataset;
        elTable.__vue__.store.states.data = dataset;
        elTable.__vue__.store.states.selection = dataset.filter((r) => r.checked);

        for (const item of dataset) {
            const tooltipSpan = el('span', 'el-tooltip', { text: item.receiverPersonShort });
            tooltipSpan.__vue__ = { content: item.receiverPersonFull };

            const mainTr = el('tr', 'el-table__row', {}, [
                el('td', 'el-table_1_column_1 el-table-column--selection', {}, [
                    el('div', 'cell', {}, [
                        el('label', item.checked ? 'el-checkbox is-checked' : 'el-checkbox', {}, [
                            el('input', '', { type: 'checkbox', checked: item.checked })
                        ])
                    ])
                ]),
                el('td', 'el-table_1_column_2', {}, [el('div', 'cell', { text: String(item.seq) })]),
                el('td', 'el-table_1_column_3', {}, [el('div', 'cell', { text: item.waybill })]),
                el('td', 'el-table_1_column_4', {}, [el('div', 'cell', { text: item.shipperShort })]),
                el('td', 'el-table_1_column_5', {}, [el('div', 'cell', { text: item.origin })]),
                el('td', 'el-table_1_column_6', {}, [el('div', 'cell', { text: item.carNo })]),
                el('td', 'el-table_1_column_7', {}, [el('div', 'cell', { text: item.goods })]),
                el('td', 'el-table_1_column_8', {}, [el('div', 'cell', { text: item.dest })]),
                el('td', 'el-table_1_column_9', {}, [el('div', 'cell', { text: item.status })]),
                el('td', 'el-table_1_column_10', {}, [el('div', 'cell', {}, [tooltipSpan])]),
                el('td', 'el-table_1_column_11', {}, [
                    el('div', 'cell', { title: item.consigneeFull, text: item.consigneeShort })
                ]),
                el('td', 'el-table_1_column_12 is-hidden', {}, [el('div', 'cell', { text: '' })]),
                el('td', 'el-table_1_column_13', {}, [el('div', 'cell', { text: item.idCard })]),
                el('td', 'el-table_1_column_14 is-hidden', {}, [el('div', 'cell', { text: '详情' })])
            ]);
            mainTbody.appendChild(mainTr);

            const fixedTr = el('tr', 'el-table__row', {}, [
                el('td', 'el-table_1_column_12', {}, [el('div', 'cell', { text: item.loadTime })]),
                el('td', 'el-table_1_column_14', {}, [el('div', 'cell', { text: '操作按钮' })])
            ]);
            fixedRightTbody.appendChild(fixedTr);
        }
    }

    let currentPage = 1;
    const pagination = el('div', 'el-pagination');
    const totalSpan = el('span', 'el-pagination__total', { text: '共 5 条' });
    const li1 = el('li', 'number active', { text: '1' });
    const li2 = el('li', 'number', { text: '2' });
    const pagerUl = el('ul', 'el-pager', {}, [li1, li2]);
    const nextBtn = el('button', 'btn-next', { type: 'button' });
    pagination.append(totalSpan, pagerUl, nextBtn);

    function setPage(p) {
        currentPage = p;
        if (p === 1) {
            li1.className = 'number active';
            li2.className = 'number';
            nextBtn.disabled = false;
            nextBtn.classList.remove('disabled');
            renderRows(PAGE1_DATA);
        } else {
            li1.className = 'number';
            li2.className = 'number active';
            nextBtn.disabled = true;
            nextBtn.classList.add('disabled');
            renderRows(PAGE2_DATA);
        }
    }

    nextBtn.addEventListener('click', () => {
        if (currentPage === 1) {
            loadingMask.style.display = 'block';
            loadingMask._visible = true;
            setTimeout(() => {
                setPage(2);
                loadingMask.style.display = 'none';
                loadingMask._visible = false;
            }, 80);
        }
    });
    li1.addEventListener('click', () => {
        if (currentPage !== 1) {
            setTimeout(() => setPage(1), 50);
        }
    });

    const container = el('div', 'page-container', {}, [elTable, pagination]);
    doc.body.appendChild(container);
    setPage(1);

    let exposedApi = null;
    const storage = new Map();

    const win = {
        document: doc,
        innerWidth: 1440,
        innerHeight: 900,
        history: {
            pushState() {},
            replaceState() {}
        },
        localStorage: {
            getItem(k) { return storage.has(k) ? storage.get(k) : null; },
            setItem(k, v) { storage.set(k, String(v)); }
        },
        getComputedStyle(target) {
            if (target === loadingMask && loadingMask._visible === false) {
                return { display: 'none', visibility: 'hidden', opacity: '0' };
            }
            return {
                display: target.style?.display || 'block',
                visibility: target.style?.visibility || 'visible',
                opacity: target.style?.opacity || '1'
            };
        },
        MutationObserver: class {
            observe() {}
            disconnect() {}
        },
        Blob: class {
            constructor(parts, opts) {
                this.parts = parts;
                this.type = opts?.type || '';
            }
        },
        URL: {
            createObjectURL(blob) {
                const url = `blob:mock/${++blobSeq}`;
                blobStore.set(url, blob.parts[0]);
                return url;
            },
            revokeObjectURL(url) {
                blobStore.delete(url);
            }
        },
        addEventListener() {},
        __TM_EXPORT_TEST_HOOK__(api) {
            exposedApi = api;
        }
    };
    win.window = win;

    return {
        win,
        doc,
        downloads,
        getApi: () => exposedApi
    };
}

// ============================================================================
// 4. Execute Userscript & Assert Extracted Data + OOXML Structure
// ============================================================================

async function run() {
    const code = verifyMetadata();
    const env = createMockEnvironment();

    const context = {
        window: env.win,
        document: env.doc,
        history: env.win.history,
        localStorage: env.win.localStorage,
        getComputedStyle: env.win.getComputedStyle,
        MutationObserver: env.win.MutationObserver,
        Blob: env.win.Blob,
        URL: env.win.URL,
        TextEncoder,
        Uint8Array,
        Uint32Array,
        DataView,
        setTimeout,
        clearTimeout,
        Promise,
        Set,
        Map,
        Date,
        Math,
        Number,
        String,
        Array,
        Object,
        Boolean,
        Error,
        RegExp,
        JSON,
        parseInt,
        parseFloat
    };
    context.globalThis = context;

    vm.runInNewContext(code, context, { filename: SCRIPT_PATH });
    const api = env.getApi();
    assert.ok(api, 'Expected test hook API to be exposed');

    const tables = api.findVisibleTables();
    assert.equal(tables.length, 1, 'Should detect 1 visible el-table');
    const targetTable = tables[0];

    // (a) Current page
    const resCurrent = api.extractTable(targetTable, { onlySelected: false, excludeActionCol: true });
    assert.deepEqual(Array.from(resCurrent.headers), [
        '序号', '运单号', '托运人', '发站', '车号', '货物名称',
        '到站', '运单状态', '领货人', '收货人', '装车时间', '身份证号'
    ]);
    assert.equal(resCurrent.rows.length, 3);
    const bytesCurrent = api.downloadXlsx(resCurrent.headers, resCurrent.rows, 'current.xlsx', '电子领货');
    const zipCurrent = parseAndValidateZip(bytesCurrent);
    const sheetCurrent = zipCurrent.get('xl/worksheets/sheet1.xml');

    assert.ok(sheetCurrent.includes('<pane ySplit="1" topLeftCell="A2"'), 'Missing freeze pane');
    assert.ok(sheetCurrent.includes('<autoFilter ref="A1:L4"/>'), 'Invalid autoFilter ref on current page');
    assert.ok(sheetCurrent.includes('北京全国棉花交易市场集团有限公司'), 'Missing recovered shipper');
    assert.ok(sheetCurrent.includes('湖南省银华棉麻产业集团股份公司'), 'Missing recovered consignee');
    assert.ok(sheetCurrent.includes('张三丰（13800138000）- 乌鲁木齐代理'), 'Missing recovered tooltip');
    assert.ok(sheetCurrent.includes('2026-12-15 09:20:00'), 'Missing fixed-right loadTime');
    assert.ok(sheetCurrent.includes('<c r="A2" s="4"><v>1</v></c>'), '序号 should be numeric');
    assert.ok(sheetCurrent.includes('t="inlineStr" s="3"><is><t xml:space="preserve">0048700</t></is>'), 'Leading zero 车号 must stay text');
    assert.ok(sheetCurrent.includes('t="inlineStr" s="1"><is><t xml:space="preserve">3408700</t></is>'), '车号 must stay text');
    assert.ok(sheetCurrent.includes('t="inlineStr" s="1"><is><t xml:space="preserve">650102199001011234</t></is>'), '18-digit ID must stay text');
    assert.ok(sheetCurrent.includes('皮棉 &amp; &lt;测试&gt; &quot;双引号&quot; &apos;单引号&apos;'), 'XML escaping failed');
    assert.ok(!sheetCurrent.includes('\x0b'), 'Illegal XML control character was not stripped');

    // (b) Selected rows only
    const resSelected = api.extractTable(targetTable, { onlySelected: true, excludeActionCol: true });
    assert.equal(resSelected.rows.length, 2);
    const bytesSelected = api.downloadXlsx(resSelected.headers, resSelected.rows, 'selected.xlsx', '已勾选');
    const zipSelected = parseAndValidateZip(bytesSelected);
    const sheetSelected = zipSelected.get('xl/worksheets/sheet1.xml');
    assert.ok(sheetSelected.includes('<autoFilter ref="A1:L3"/>'), 'Invalid autoFilter ref on selected export');
    assert.ok(sheetSelected.includes('<c r="A2" s="4"><v>1</v></c>'));
    assert.ok(sheetSelected.includes('<c r="A3" s="5"><v>3</v></c>'));
    assert.ok(!sheetSelected.includes('0048700'), 'Unchecked row 2 should not appear in selected export');

    // (c) Multi-page pagination
    const progressEvents = [];
    const resAll = await api.exportAllPages(
        targetTable,
        { excludeActionCol: true },
        { onProgress: (p, count) => progressEvents.push({ p, count }) }
    );
    assert.equal(resAll.pages, 2);
    assert.equal(resAll.rows.length, 5);
    assert.deepEqual(progressEvents, [{ p: 1, count: 3 }, { p: 2, count: 5 }]);
    const zipAll = parseAndValidateZip(resAll.bytes);
    const sheetAll = zipAll.get('xl/worksheets/sheet1.xml');
    assert.ok(sheetAll.includes('<autoFilter ref="A1:L6"/>'), 'Invalid autoFilter ref on multi-page export');
    assert.ok(sheetAll.includes('BCRZJ0000118'), 'Missing page 2 row data');
    assert.equal(env.downloads.length, 3);

    console.log('ALL METADATA, E2E EXTRACTION & OOXML ZIP CHECKS PASSED!');
}

run().catch((err) => {
    console.error(err);
    process.exit(1);
});
