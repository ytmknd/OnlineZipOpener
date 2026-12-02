// =====================================================================
// Office 文書ビュアー（Word / Excel / PowerPoint）
// メモリ上の Blob をブラウザ内で描画する。ファイルは外部に送信しない。
// ライブラリは lib/ に同梱し、Office 文書を開いたときにだけ読み込む。
// app.js の extractedFiles / downloadFile / formatFileSize、
// viewer.js の escapeText を利用する。
// =====================================================================

const OFFICE_LIBS = {
    jszip: 'lib/jszip/jszip.min.js',
    docx: 'lib/docx-preview/docx-preview.min.js',
    xlsx: 'lib/xlsx/xlsx.full.min.js'
};
const SHEET_MAX_ROWS = 2000;   // 1シートで描画する最大行数
const SHEET_MAX_COLS = 200;    // 1シートで描画する最大列数

const officeDialog = document.getElementById('officeDialog');
const officeTitle = document.getElementById('officeTitle');
const officeMeta = document.getElementById('officeMeta');
const officeBody = document.getElementById('officeBody');
const officeTabs = document.getElementById('officeTabs');
const officeStatus = document.getElementById('officeStatus');
const officeCloseBtn = document.getElementById('officeCloseBtn');
const officeDownloadBtn = document.getElementById('officeDownloadBtn');

const officeState = {
    index: -1,
    seq: 0,
    objectUrls: [],   // 閉じるときに解放する blob URL
    workbook: null
};

const OFFICE_LABELS = { docx: 'Word 文書', sheet: 'スプレッドシート', pptx: 'PowerPoint' };

// ---------- 種別判定 ----------

// 拡張子とファイル先頭のシグネチャから Office 文書の種別を返す（該当しなければ null）
function officeKindOf(name, head) {
    const ext = (name.split('/').pop().split('.').pop() || '').toLowerCase();
    const isZip = head.length >= 4 && head[0] === 0x50 && head[1] === 0x4b && head[2] === 0x03 && head[3] === 0x04;
    const isCfb = head.length >= 8 && head[0] === 0xd0 && head[1] === 0xcf && head[2] === 0x11 && head[3] === 0xe0 &&
        head[4] === 0xa1 && head[5] === 0xb1 && head[6] === 0x1a && head[7] === 0xe1;

    if (isZip && ['docx', 'docm', 'dotx', 'dotm'].includes(ext)) return 'docx';
    if (isZip && ['xlsx', 'xlsm', 'xltx', 'xltm', 'xlsb', 'ods'].includes(ext)) return 'sheet';
    if (isZip && ['pptx', 'pptm', 'ppsx', 'ppsm', 'potx', 'potm'].includes(ext)) return 'pptx';
    // 旧形式 .xls（CFB）。HTML/XML 形式の .xls も SheetJS で読める
    if (ext === 'xls' && (isCfb || classifyBytes(head) === 'text')) return 'sheet';
    return null;
}

// ---------- ライブラリの遅延読み込み ----------

const loadedScripts = {};

function loadScript(src) {
    if (!loadedScripts[src]) {
        loadedScripts[src] = new Promise((resolve, reject) => {
            const script = document.createElement('script');
            script.src = src;
            script.onload = resolve;
            script.onerror = () => {
                delete loadedScripts[src];
                reject(new Error(`ライブラリ ${src} を読み込めませんでした`));
            };
            document.head.appendChild(script);
        });
    }
    return loadedScripts[src];
}

// ---------- 開く・閉じる ----------

async function openOfficeViewer(index) {
    const file = extractedFiles[index];
    if (!file) return;
    const seq = ++officeState.seq;
    clearOfficeView();

    officeState.index = index;
    officeTitle.textContent = file.name;
    officeMeta.textContent = `${formatFileSize(file.size)} ・ ${OFFICE_LABELS[file.kind] || ''}`;
    officeStatus.textContent = '読み込み中...';
    officeDialog.style.display = 'flex';
    document.body.style.overflow = 'hidden';
    officeCloseBtn.focus();

    // 描画処理の途中で閉じられたり、別のファイルが開かれたりしたら中断する
    const isStale = () => seq !== officeState.seq;

    try {
        const buffer = await file.blob.arrayBuffer();
        if (isStale()) return;
        if (file.kind === 'docx') {
            await renderDocx(buffer, isStale);
        } else if (file.kind === 'sheet') {
            await renderWorkbook(buffer, isStale);
        } else if (file.kind === 'pptx') {
            await renderPptx(buffer, isStale);
        }
        if (isStale()) return;
        if (officeStatus.textContent === '読み込み中...') officeStatus.textContent = '';
    } catch (error) {
        if (isStale()) return;
        console.error('Office 文書の表示エラー:', error);
        officeBody.textContent = '';
        officeStatus.textContent = '⚠️ 表示できません: ' + (error && error.message ? error.message : error) +
            '（パスワード付きや破損したファイルは表示できません。ダウンロードして Office で開いてください）';
    }
}

function clearOfficeView() {
    officeBody.innerHTML = '';
    officeBody.scrollTop = 0;
    officeBody.scrollLeft = 0;
    officeBody.className = 'office-body';
    officeTabs.innerHTML = '';
    officeTabs.style.display = 'none';
    officeStatus.textContent = '';
    officeState.workbook = null;
    for (const url of officeState.objectUrls) URL.revokeObjectURL(url);
    officeState.objectUrls = [];
}

function closeOfficeViewer() {
    officeState.seq++;
    officeDialog.style.display = 'none';
    document.body.style.overflow = '';
    clearOfficeView();
}

officeCloseBtn.addEventListener('click', closeOfficeViewer);
officeDownloadBtn.addEventListener('click', () => {
    if (officeState.index >= 0) downloadFile(officeState.index);
});
officeDialog.addEventListener('click', (e) => {
    if (e.target === officeDialog) closeOfficeViewer();
});
document.addEventListener('keydown', (e) => {
    if (officeDialog.style.display !== 'none' && e.key === 'Escape') {
        e.preventDefault();
        closeOfficeViewer();
    }
});

// 文書由来のリンクを安全なものだけに制限する（javascript: などを無効化）
function sanitizeLinks(root) {
    for (const a of root.querySelectorAll('a[href]')) {
        const href = a.getAttribute('href') || '';
        if (href.startsWith('#')) continue;
        if (/^(https?:|mailto:)/i.test(href.trim())) {
            a.target = '_blank';
            a.rel = 'noopener noreferrer';
        } else {
            a.removeAttribute('href');
        }
    }
}

// =====================================================================
// Word (.docx)
// =====================================================================

async function renderDocx(buffer, isStale) {
    await loadScript(OFFICE_LIBS.jszip);
    await loadScript(OFFICE_LIBS.docx);
    if (isStale()) return;

    officeBody.classList.add('office-docx');
    const container = document.createElement('div');
    officeBody.appendChild(container);
    await docx.renderAsync(buffer, container, container, {
        inWrapper: true,
        ignoreLastRenderedPageBreak: true,
        breakPages: true,
        renderHeaders: true,
        renderFooters: true,
        renderFootnotes: true,
        renderEndnotes: true,
        useBase64URL: true   // blob URL を残さない（閉じれば DOM ごと解放される）
    });
    if (isStale()) return;
    sanitizeLinks(container);
}

// =====================================================================
// Excel (.xlsx / .xls / .ods など)
// =====================================================================

async function renderWorkbook(buffer, isStale) {
    await loadScript(OFFICE_LIBS.xlsx);
    if (isStale()) return;

    const workbook = XLSX.read(buffer, { type: 'array', cellHTML: false, cellFormula: false });
    officeState.workbook = workbook;
    officeBody.classList.add('office-sheet');

    const hiddenInfo = (workbook.Workbook && workbook.Workbook.Sheets) || [];
    officeTabs.innerHTML = '';
    workbook.SheetNames.forEach((name, i) => {
        const btn = document.createElement('button');
        btn.className = 'office-tab';
        const hidden = hiddenInfo[i] && hiddenInfo[i].Hidden;
        btn.textContent = name + (hidden ? '（非表示）' : '');
        if (hidden) btn.classList.add('hidden-sheet');
        btn.addEventListener('click', () => showSheet(i));
        officeTabs.appendChild(btn);
    });
    officeTabs.style.display = workbook.SheetNames.length > 0 ? 'flex' : 'none';

    // 最初に表示するのは、非表示でない最初のシート
    const first = workbook.SheetNames.findIndex((_, i) => !(hiddenInfo[i] && hiddenInfo[i].Hidden));
    showSheet(first >= 0 ? first : 0);
}

function showSheet(i) {
    const workbook = officeState.workbook;
    if (!workbook) return;
    const name = workbook.SheetNames[i];
    [...officeTabs.children].forEach((b, j) => b.classList.toggle('active', j === i));
    officeBody.scrollTop = 0;
    officeBody.scrollLeft = 0;

    const ws = workbook.Sheets[name];
    if (!ws || !ws['!ref']) {
        officeBody.innerHTML = '<div class="office-empty">（空のシート）</div>';
        officeStatus.textContent = `シート「${name}」`;
        return;
    }

    const range = XLSX.utils.decode_range(ws['!ref']);
    const lastRow = Math.min(range.e.r, range.s.r + SHEET_MAX_ROWS - 1);
    const lastCol = Math.min(range.e.c, range.s.c + SHEET_MAX_COLS - 1);

    // 結合セル: 左上セルに rowspan/colspan、それ以外は描画しない
    const spans = new Map();
    const covered = new Set();
    for (const m of ws['!merges'] || []) {
        spans.set(`${m.s.r},${m.s.c}`, { rs: m.e.r - m.s.r + 1, cs: m.e.c - m.s.c + 1 });
        for (let r = m.s.r; r <= m.e.r; r++) {
            for (let c = m.s.c; c <= m.e.c; c++) {
                if (r !== m.s.r || c !== m.s.c) covered.add(`${r},${c}`);
            }
        }
    }

    const html = ['<table class="sheet-table"><thead><tr><th class="corner"></th>'];
    for (let c = range.s.c; c <= lastCol; c++) {
        html.push(`<th>${XLSX.utils.encode_col(c)}</th>`);
    }
    html.push('</tr></thead><tbody>');

    const dense = Array.isArray(ws['!data']) ? ws['!data'] : null;
    for (let r = range.s.r; r <= lastRow; r++) {
        html.push(`<tr><th>${r + 1}</th>`);
        for (let c = range.s.c; c <= lastCol; c++) {
            const key = `${r},${c}`;
            if (covered.has(key)) continue;
            const cell = dense ? (dense[r] && dense[r][c]) : ws[XLSX.utils.encode_cell({ r, c })];
            let text = '';
            if (cell) {
                text = cell.w !== undefined ? cell.w : XLSX.utils.format_cell(cell);
            }
            const span = spans.get(key);
            let attrs = '';
            if (span) {
                const rs = Math.min(span.rs, lastRow - r + 1);
                const cs = Math.min(span.cs, lastCol - c + 1);
                if (rs > 1) attrs += ` rowspan="${rs}"`;
                if (cs > 1) attrs += ` colspan="${cs}"`;
            }
            const cls = cell && (cell.t === 'n' || cell.t === 'd') ? ' class="num"' : (cell && cell.t === 'e' ? ' class="err"' : '');
            html.push(`<td${attrs}${cls}>${escapeText(String(text))}</td>`);
        }
        html.push('</tr>');
    }
    html.push('</tbody></table>');
    officeBody.innerHTML = html.join('');

    const totalRows = range.e.r - range.s.r + 1;
    const totalCols = range.e.c - range.s.c + 1;
    let status = `シート「${name}」 ・ ${totalRows.toLocaleString()} 行 × ${totalCols.toLocaleString()} 列`;
    if (totalRows > SHEET_MAX_ROWS || totalCols > SHEET_MAX_COLS) {
        status += `（先頭 ${Math.min(totalRows, SHEET_MAX_ROWS).toLocaleString()} 行 × ${Math.min(totalCols, SHEET_MAX_COLS)} 列のみ表示。全体はダウンロードして確認してください）`;
    }
    officeStatus.textContent = status;
}

// =====================================================================
// PowerPoint (.pptx)
// レイアウトは再現せず、スライドごとにテキスト・表・画像・ノートを並べて表示する。
// =====================================================================

const PPTX_IMAGE_TYPES = {
    png: 'image/png', jpg: 'image/jpeg', jpeg: 'image/jpeg', gif: 'image/gif',
    bmp: 'image/bmp', webp: 'image/webp', svg: 'image/svg+xml'
};

async function renderPptx(buffer, isStale) {
    await loadScript(OFFICE_LIBS.jszip);
    if (isStale()) return;

    const pkg = await JSZip.loadAsync(buffer);
    const presentation = await readXmlPart(pkg, 'ppt/presentation.xml');
    if (!presentation) throw new Error('ppt/presentation.xml が見つかりません');
    const presRels = await readRels(pkg, 'ppt/presentation.xml');

    const slidePaths = [];
    for (const sldId of elementsByLocalName(presentation, 'sldId')) {
        const rid = relId(sldId);
        if (rid && presRels[rid]) slidePaths.push(presRels[rid].target);
    }

    officeBody.classList.add('office-pptx');
    const deck = document.createElement('div');
    deck.className = 'pptx-deck';
    officeBody.appendChild(deck);

    let imageCount = 0;
    for (let i = 0; i < slidePaths.length; i++) {
        if (isStale()) return;
        officeStatus.textContent = `読み込み中... (${i + 1}/${slidePaths.length})`;
        const path = slidePaths[i];
        const slideXml = await readXmlPart(pkg, path);
        if (!slideXml) continue;
        const rels = await readRels(pkg, path);

        const card = document.createElement('section');
        card.className = 'pptx-slide';
        const header = document.createElement('div');
        header.className = 'pptx-slide-no';
        const hidden = slideXml.documentElement.getAttribute('show') === '0';
        header.textContent = `スライド ${i + 1} / ${slidePaths.length}` + (hidden ? '（非表示スライド）' : '');
        card.appendChild(header);

        const content = document.createElement('div');
        content.className = 'pptx-slide-content';
        const spTree = elementsByLocalName(slideXml, 'spTree')[0];
        if (spTree) imageCount += await renderShapeTree(spTree, content, pkg, rels);
        if (!content.hasChildNodes()) {
            const empty = document.createElement('div');
            empty.className = 'pptx-note-text';
            empty.textContent = '（テキストや画像はありません）';
            content.appendChild(empty);
        }
        card.appendChild(content);

        // ノート
        const notesRel = Object.values(rels).find(r => r.type.endsWith('/notesSlide'));
        if (notesRel) {
            const notesXml = await readXmlPart(pkg, notesRel.target);
            const notesText = notesXml ? extractNotesText(notesXml) : '';
            if (notesText) {
                const details = document.createElement('details');
                details.className = 'pptx-notes';
                const summary = document.createElement('summary');
                summary.textContent = 'ノート';
                const body = document.createElement('div');
                body.textContent = notesText;
                details.append(summary, body);
                card.appendChild(details);
            }
        }
        deck.appendChild(card);
    }

    if (isStale()) return;
    officeStatus.textContent = `${slidePaths.length} 枚のスライド ・ 画像 ${imageCount} 枚` +
        ' ・ テキストと画像のみの簡易表示です（レイアウトは再現しません）';
}

// spTree の子要素を文書順にたどって描画し、描画した画像の数を返す
async function renderShapeTree(node, out, pkg, rels) {
    let images = 0;
    for (const child of node.children) {
        switch (child.localName) {
            case 'sp':
                renderTextShape(child, out);
                break;
            case 'grpSp':
                images += await renderShapeTree(child, out, pkg, rels);
                break;
            case 'pic':
                images += await renderPicture(child, out, pkg, rels);
                break;
            case 'graphicFrame':
                renderGraphicFrame(child, out);
                break;
            case 'AlternateContent': {
                // 互換用の Fallback があればそれを、無ければ Choice を使う
                const alt = [...child.children].find(c => c.localName === 'Fallback') ||
                    [...child.children].find(c => c.localName === 'Choice');
                if (alt) images += await renderShapeTree(alt, out, pkg, rels);
                break;
            }
        }
    }
    return images;
}

function placeholderType(shape) {
    const ph = elementsByLocalName(shape, 'ph')[0];
    return ph ? (ph.getAttribute('type') || 'body') : null;
}

function renderTextShape(shape, out) {
    const phType = placeholderType(shape);
    // スライド番号・日付のプレースホルダーは省く
    if (phType === 'sldNum' || phType === 'dt') return;
    const txBody = [...shape.children].find(c => c.localName === 'txBody');
    if (!txBody) return;

    const paragraphs = paragraphsOf(txBody);
    if (paragraphs.length === 0) return;

    const isTitle = phType === 'title' || phType === 'ctrTitle';
    const block = document.createElement('div');
    block.className = 'pptx-shape' + (isTitle ? ' pptx-title' : '') + (phType === 'subTitle' ? ' pptx-subtitle' : '');
    for (const p of paragraphs) {
        const el = document.createElement(isTitle ? 'h3' : 'p');
        el.textContent = p.text;
        if (p.level > 0) el.style.marginLeft = (p.level * 1.5) + 'em';
        block.appendChild(el);
    }
    out.appendChild(block);
}

// a:p ごとの { text, level } を返す（空の段落は除く）
function paragraphsOf(container) {
    const result = [];
    for (const p of elementsByLocalName(container, 'p')) {
        if (p.namespaceURI !== 'http://schemas.openxmlformats.org/drawingml/2006/main') continue;
        let text = '';
        const walker = p.ownerDocument.createTreeWalker(p, NodeFilter.SHOW_ELEMENT);
        let n = walker.nextNode();
        while (n) {
            if (n.localName === 't') text += n.textContent;
            else if (n.localName === 'br') text += '\n';
            else if (n.localName === 'tab') text += '\t';
            n = walker.nextNode();
        }
        if (text.trim() === '') continue;
        const pPr = [...p.children].find(c => c.localName === 'pPr');
        const level = pPr ? parseInt(pPr.getAttribute('lvl') || '0', 10) || 0 : 0;
        result.push({ text, level });
    }
    return result;
}

async function renderPicture(pic, out, pkg, rels) {
    const blip = elementsByLocalName(pic, 'blip')[0];
    const rid = blip ? (blip.getAttributeNS(REL_NS, 'embed') || blip.getAttribute('r:embed')) : null;
    const rel = rid ? rels[rid] : null;
    if (!rel) return 0;
    const ext = rel.target.split('.').pop().toLowerCase();
    const mime = PPTX_IMAGE_TYPES[ext];
    const entry = pkg.file(rel.target);
    if (!entry) return 0;
    if (!mime) {
        const note = document.createElement('div');
        note.className = 'pptx-note-text';
        note.textContent = `（${ext.toUpperCase()} 形式の画像はブラウザで表示できません）`;
        out.appendChild(note);
        return 0;
    }
    const data = await entry.async('uint8array');
    const url = URL.createObjectURL(new Blob([data], { type: mime }));
    officeState.objectUrls.push(url);
    const img = document.createElement('img');
    img.className = 'pptx-image';
    img.src = url;
    const descr = elementsByLocalName(pic, 'cNvPr')[0];
    img.alt = descr ? (descr.getAttribute('descr') || descr.getAttribute('name') || '') : '';
    out.appendChild(img);
    return 1;
}

function renderGraphicFrame(frame, out) {
    const tbl = elementsByLocalName(frame, 'tbl')[0];
    if (tbl) {
        const table = document.createElement('table');
        table.className = 'pptx-table';
        for (const tr of [...tbl.children].filter(c => c.localName === 'tr')) {
            const row = document.createElement('tr');
            for (const tc of [...tr.children].filter(c => c.localName === 'tc')) {
                // 結合で隠れるセルは描画しない
                if (tc.getAttribute('hMerge') === '1' || tc.getAttribute('vMerge') === '1') continue;
                const td = document.createElement('td');
                const gridSpan = parseInt(tc.getAttribute('gridSpan') || '1', 10);
                const rowSpan = parseInt(tc.getAttribute('rowSpan') || '1', 10);
                if (gridSpan > 1) td.colSpan = gridSpan;
                if (rowSpan > 1) td.rowSpan = rowSpan;
                td.textContent = paragraphsOf(tc).map(p => p.text).join('\n');
                row.appendChild(td);
            }
            table.appendChild(row);
        }
        out.appendChild(table);
        return;
    }
    const uri = (elementsByLocalName(frame, 'graphicData')[0] || {}).getAttribute?.('uri') || '';
    const label = uri.includes('/chart') ? 'グラフ' : uri.includes('/diagram') ? 'SmartArt' : 'オブジェクト';
    const note = document.createElement('div');
    note.className = 'pptx-note-text';
    note.textContent = `（${label}は表示できません）`;
    out.appendChild(note);
}

function extractNotesText(notesXml) {
    const texts = [];
    for (const sp of elementsByLocalName(notesXml, 'sp')) {
        if (placeholderType(sp) !== 'body') continue;
        texts.push(...paragraphsOf(sp).map(p => p.text));
    }
    return texts.join('\n');
}

// ---------- OOXML パッケージの読み取り ----------

const REL_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

function elementsByLocalName(root, localName) {
    return [...root.getElementsByTagNameNS('*', localName)];
}

function relId(el) {
    return el.getAttributeNS(REL_NS, 'id') || el.getAttribute('r:id');
}

async function readXmlPart(pkg, path) {
    const entry = pkg.file(path);
    if (!entry) return null;
    const text = await entry.async('string');
    const doc = new DOMParser().parseFromString(text, 'application/xml');
    if (doc.getElementsByTagName('parsererror').length > 0) return null;
    return doc;
}

// パーツの .rels を読み、{ rId: { target(パッケージ内の絶対パス), type } } を返す
async function readRels(pkg, partPath) {
    const dir = partPath.includes('/') ? partPath.slice(0, partPath.lastIndexOf('/')) : '';
    const file = partPath.slice(partPath.lastIndexOf('/') + 1);
    const relsPath = (dir ? dir + '/' : '') + '_rels/' + file + '.rels';
    const doc = await readXmlPart(pkg, relsPath);
    const rels = {};
    if (!doc) return rels;
    for (const rel of elementsByLocalName(doc, 'Relationship')) {
        if (rel.getAttribute('TargetMode') === 'External') continue;
        rels[rel.getAttribute('Id')] = {
            target: resolvePartPath(dir, rel.getAttribute('Target') || ''),
            type: rel.getAttribute('Type') || ''
        };
    }
    return rels;
}

function resolvePartPath(baseDir, target) {
    const parts = target.startsWith('/') ? [] : (baseDir ? baseDir.split('/') : []);
    for (const seg of target.replace(/^\//, '').split('/')) {
        if (seg === '..') parts.pop();
        else if (seg !== '.' && seg !== '') parts.push(seg);
    }
    return parts.join('/');
}
