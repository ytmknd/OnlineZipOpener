// =====================================================================
// テキストビュアー
// ZIP 内のファイルをディスクに書き出さず、メモリ上の Blob から直接表示する。
// 大きなログでも軽快に動くよう、表示範囲の行だけを描画する（仮想スクロール）。
// app.js の extractedFiles / downloadFile / formatFileSize を利用する。
// =====================================================================

const SNIFF_BYTES = 8192;
const LINE_HEIGHT = 20;          // style.css の .vline の高さと一致させること
const OVERSCAN = 30;             // 画面外に余分に描画する行数
const MAX_RENDER_CHARS = 100000; // 1行あたりの描画上限（極端に長い行対策）

const viewerDialog = document.getElementById('viewerDialog');
const viewerTitle = document.getElementById('viewerTitle');
const viewerMeta = document.getElementById('viewerMeta');
const viewerCloseBtn = document.getElementById('viewerCloseBtn');
const viewerSearch = document.getElementById('viewerSearch');
const viewerPrevBtn = document.getElementById('viewerPrevBtn');
const viewerNextBtn = document.getElementById('viewerNextBtn');
const viewerCount = document.getElementById('viewerCount');
const viewerFilter = document.getElementById('viewerFilter');
const viewerCase = document.getElementById('viewerCase');
const viewerRegex = document.getElementById('viewerRegex');
const viewerEncoding = document.getElementById('viewerEncoding');
const viewerJsonBtn = document.getElementById('viewerJsonBtn');
const viewerCopyBtn = document.getElementById('viewerCopyBtn');
const viewerDownloadBtn = document.getElementById('viewerDownloadBtn');
const viewerBody = document.getElementById('viewerBody');
const viewerSpacer = document.getElementById('viewerSpacer');
const viewerLines = document.getElementById('viewerLines');
const viewerStatus = document.getElementById('viewerStatus');

const viewerState = {
    index: -1,
    bytes: null,         // 表示対象のバイト列（.gz は展開済み）
    gzipped: false,
    encoding: '',
    rawText: '',
    jsonMode: false,
    lines: [],
    matchLines: [],      // 一致した行（元の行番号, 0始まり）
    matchTotal: 0,       // 一致箇所の総数
    current: -1,         // matchLines 内の現在位置
    regex: null,
    displayed: null,     // 一致行のみ表示時は matchLines、通常時は null（全行）
    openSeq: 0
};

// ---------- 種別判定 ----------

// 先頭バイトを見てテキスト / gzip / バイナリを判定（拡張子には頼らない）
async function sniffKind(blob, name = '') {
    try {
        const head = new Uint8Array(await blob.slice(0, SNIFF_BYTES).arrayBuffer());
        // Office 文書（office.js）は拡張子とシグネチャの両方で判定する
        const office = typeof officeKindOf === 'function' ? officeKindOf(name, head) : null;
        return office || classifyBytes(head);
    } catch (e) {
        console.warn('種別判定に失敗:', e);
        return 'binary';
    }
}

function classifyBytes(head) {
    if (head.length >= 2 && head[0] === 0x1f && head[1] === 0x8b) return 'gzip';
    if (isPdf(head)) return 'pdf';
    if (head.length === 0) return 'text';
    if (hasUtf16Bom(head)) return 'text';
    let control = 0;
    for (let i = 0; i < head.length; i++) {
        const b = head[i];
        if (b === 0x00) return 'binary';
        // タブ・改行・CR・FF・ESC 以外の制御文字を数える
        if (b < 0x20 && b !== 0x09 && b !== 0x0a && b !== 0x0d && b !== 0x0c && b !== 0x1b) control++;
    }
    return control / head.length > 0.1 ? 'binary' : 'text';
}

// PDF のシグネチャ "%PDF-" を探す（仕様上、先頭 1024 バイト以内に現れればよい）
function isPdf(b) {
    const limit = Math.min(b.length - 5, 1024);
    for (let i = 0; i <= limit; i++) {
        if (b[i] === 0x25 && b[i + 1] === 0x50 && b[i + 2] === 0x44 && b[i + 3] === 0x46 && b[i + 4] === 0x2d) {
            return true;
        }
    }
    return false;
}

function hasUtf16Bom(b) {
    return b.length >= 2 && ((b[0] === 0xff && b[1] === 0xfe) || (b[0] === 0xfe && b[1] === 0xff));
}

// ---------- 読み込み・デコード ----------

async function gunzip(blob) {
    if (typeof DecompressionStream === 'undefined') {
        throw new Error('このブラウザは gzip 展開 (DecompressionStream) に対応していません');
    }
    const stream = blob.stream().pipeThrough(new DecompressionStream('gzip'));
    return new Uint8Array(await new Response(stream).arrayBuffer());
}

function detectEncoding(bytes) {
    if (bytes.length >= 3 && bytes[0] === 0xef && bytes[1] === 0xbb && bytes[2] === 0xbf) return 'utf-8';
    if (bytes.length >= 2 && bytes[0] === 0xff && bytes[1] === 0xfe) return 'utf-16le';
    if (bytes.length >= 2 && bytes[0] === 0xfe && bytes[1] === 0xff) return 'utf-16be';
    try {
        new TextDecoder('utf-8', { fatal: true }).decode(bytes);
        return 'utf-8';
    } catch (e) {
        // UTF-8 として不正 → 日本語系エンコーディングを推定
    }
    if (typeof Encoding !== 'undefined') {
        const sample = bytes.length > 262144 ? bytes.subarray(0, 262144) : bytes;
        const detected = Encoding.detect(sample);
        if (detected === 'EUCJP') return 'euc-jp';
        if (detected === 'UTF16LE') return 'utf-16le';
        if (detected === 'UTF16BE') return 'utf-16be';
    }
    return 'shift_jis';
}

function decodeBytes(bytes, encoding) {
    // TextDecoder は既定で BOM を取り除く
    return new TextDecoder(encoding).decode(bytes);
}

// ---------- 開く・閉じる ----------

async function openViewer(index) {
    const file = extractedFiles[index];
    if (!file) return;
    const seq = ++viewerState.openSeq;

    viewerState.index = index;
    viewerState.jsonMode = false;
    viewerState.bytes = null;
    viewerState.encoding = '';
    viewerTitle.textContent = file.name;
    viewerMeta.textContent = '読み込み中...';
    viewerEncoding.value = 'auto';
    viewerFilter.checked = false;
    viewerSearch.value = '';
    viewerLines.innerHTML = '';
    viewerSpacer.style.height = '0px';
    viewerStatus.textContent = '';
    viewerDialog.style.display = 'flex';
    document.body.style.overflow = 'hidden';
    viewerBody.scrollTop = 0;
    viewerBody.scrollLeft = 0;

    try {
        let bytes;
        viewerState.gzipped = file.kind === 'gzip';
        if (viewerState.gzipped) {
            bytes = await gunzip(file.blob);
            if (classifyBytes(bytes.subarray(0, SNIFF_BYTES)) !== 'text') {
                throw new Error('gzip を展開しましたが、中身はテキストではありません');
            }
        } else {
            bytes = new Uint8Array(await file.blob.arrayBuffer());
        }
        if (seq !== viewerState.openSeq) return; // 途中で閉じられた / 別ファイルが開かれた
        viewerState.bytes = bytes;
        loadText();
        viewerSearch.focus();
    } catch (error) {
        if (seq !== viewerState.openSeq) return;
        console.error('ビュアー読み込みエラー:', error);
        viewerMeta.textContent = '';
        viewerStatus.textContent = '⚠️ 表示できません: ' + error.message;
        setLines([]);
    }
}

function closeViewer() {
    viewerState.openSeq++;
    viewerDialog.style.display = 'none';
    document.body.style.overflow = '';
    viewerState.bytes = null;
    viewerState.rawText = '';
    viewerState.lines = [];
    viewerState.matchLines = [];
    viewerState.displayed = null;
    viewerLines.innerHTML = '';
}

// バイト列をデコードして行に分割し、表示を作り直す
function loadText() {
    const bytes = viewerState.bytes;
    if (!bytes) return;
    const selected = viewerEncoding.value;
    const encoding = selected === 'auto' ? detectEncoding(bytes) : selected;
    viewerState.encoding = encoding;
    viewerState.rawText = decodeBytes(bytes, encoding);
    viewerState.jsonMode = false;
    applyTextMode();
}

function applyTextMode() {
    let text = viewerState.rawText;
    if (viewerState.jsonMode) {
        try {
            text = JSON.stringify(JSON.parse(text), null, 2);
        } catch (e) {
            viewerState.jsonMode = false;
            viewerStatus.textContent = '⚠️ JSON として解析できませんでした: ' + e.message;
        }
    }
    viewerJsonBtn.classList.toggle('active', viewerState.jsonMode);
    const lines = text.length === 0 ? [] : text.split(/\r\n|\r|\n/);
    // 末尾の改行による空行は表示しない
    if (lines.length > 1 && lines[lines.length - 1] === '') lines.pop();
    setLines(lines);
}

function setLines(lines) {
    viewerState.lines = lines;
    const file = extractedFiles[viewerState.index];
    const parts = [];
    if (file && viewerState.bytes) {
        parts.push(formatFileSize(file.size) +
            (viewerState.gzipped ? ` (gzip 展開後 ${formatFileSize(viewerState.bytes.length)})` : ''));
        parts.push(`${lines.length.toLocaleString()} 行`);
        if (viewerState.encoding) {
            parts.push(viewerState.encoding.toUpperCase() + (viewerEncoding.value === 'auto' ? ' (自動判定)' : ''));
        }
        if (viewerState.jsonMode) parts.push('JSON 整形表示');
        viewerMeta.textContent = parts.join(' ・ ');
    }
    // 行番号の桁数に合わせて行番号欄の幅を決める
    viewerLines.style.setProperty('--gutter-ch', String(Math.max(3, String(lines.length).length)));
    runSearch(false);
}

// ---------- 検索 ----------

function buildRegex() {
    const q = viewerSearch.value;
    if (!q) return null;
    const flags = viewerCase.checked ? 'g' : 'gi';
    const source = viewerRegex.checked ? q : q.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    return new RegExp(source, flags);
}

function runSearch(keepPosition) {
    let regex = null;
    viewerSearch.classList.remove('invalid');
    try {
        regex = buildRegex();
    } catch (e) {
        viewerSearch.classList.add('invalid');
    }
    viewerState.regex = regex;

    const prevLine = keepPosition && viewerState.current >= 0 ? viewerState.matchLines[viewerState.current] : -1;
    const matchLines = [];
    let total = 0;
    if (regex) {
        const lines = viewerState.lines;
        for (let i = 0; i < lines.length; i++) {
            const n = countMatches(regex, lines[i]);
            if (n > 0) {
                matchLines.push(i);
                total += n;
            }
        }
    }
    viewerState.matchLines = matchLines;
    viewerState.matchTotal = total;
    viewerState.current = -1;
    if (matchLines.length > 0) {
        // 以前の位置（または画面の先頭）以降で最初の一致を現在位置にする
        const from = prevLine >= 0 ? prevLine : firstVisibleOriginalLine();
        const idx = matchLines.findIndex(l => l >= from);
        viewerState.current = idx >= 0 ? idx : 0;
    }

    viewerState.displayed = viewerFilter.checked && regex ? matchLines : null;
    updateCount();
    renderLines(true);
    if (viewerState.current >= 0) {
        scrollToCurrent();
        renderLines(false);
    }
}

function countMatches(regex, line) {
    regex.lastIndex = 0;
    let n = 0;
    let m;
    while ((m = regex.exec(line)) !== null) {
        if (m[0].length === 0) {
            regex.lastIndex++; // 空文字一致での無限ループ防止
            if (regex.lastIndex > line.length) break;
            continue;
        }
        n++;
    }
    return n;
}

function updateCount() {
    if (viewerSearch.classList.contains('invalid')) {
        viewerCount.textContent = '正規表現が不正です';
        return;
    }
    if (!viewerState.regex) {
        viewerCount.textContent = '';
        return;
    }
    if (viewerState.matchLines.length === 0) {
        viewerCount.textContent = '一致なし';
        return;
    }
    viewerCount.textContent =
        `${viewerState.current + 1} / ${viewerState.matchLines.length.toLocaleString()} 行` +
        ` (${viewerState.matchTotal.toLocaleString()} 件)`;
}

function moveMatch(delta) {
    const n = viewerState.matchLines.length;
    if (n === 0) return;
    viewerState.current = (viewerState.current + delta + n) % n;
    updateCount();
    scrollToCurrent();
    renderLines(false);
}

// 元の行番号 → 表示上の位置
function displayIndexOf(originalLine) {
    if (!viewerState.displayed) return originalLine;
    // 一致行のみ表示時は displayed === matchLines なので current がそのまま位置になる
    return viewerState.matchLines[viewerState.current] === originalLine
        ? viewerState.current
        : viewerState.displayed.indexOf(originalLine);
}

function firstVisibleOriginalLine() {
    const pos = Math.floor(viewerBody.scrollTop / LINE_HEIGHT);
    if (!viewerState.displayed) return pos;
    return viewerState.displayed[pos] ?? 0;
}

function scrollToCurrent() {
    if (viewerState.current < 0) return;
    const pos = displayIndexOf(viewerState.matchLines[viewerState.current]);
    if (pos < 0) return;
    const top = pos * LINE_HEIGHT;
    const viewTop = viewerBody.scrollTop;
    const viewBottom = viewTop + viewerBody.clientHeight;
    if (top < viewTop || top + LINE_HEIGHT > viewBottom) {
        viewerBody.scrollTop = Math.max(0, top - viewerBody.clientHeight / 3);
    }
    // 一致箇所が横にはみ出していれば横スクロールも合わせる
    requestAnimationFrame(() => {
        const mark = viewerLines.querySelector('.vline.current mark');
        if (!mark) return;
        const gutter = viewerLines.querySelector('.vline.current .ln');
        const gutterWidth = gutter ? gutter.offsetWidth : 0;
        const left = mark.offsetLeft;
        const visibleLeft = viewerBody.scrollLeft + gutterWidth;
        const visibleRight = viewerBody.scrollLeft + viewerBody.clientWidth - 40;
        if (left < visibleLeft || left > visibleRight) {
            viewerBody.scrollLeft = Math.max(0, left - gutterWidth - 40);
        }
    });
}

// ---------- 描画（仮想スクロール） ----------

function escapeText(s) {
    return s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
}

// 一致箇所を <mark> で囲んだ HTML を作る（各断片は必ずエスケープする）
function highlightLine(text, regex) {
    if (!regex) return escapeText(text);
    regex.lastIndex = 0;
    let out = '';
    let last = 0;
    let m;
    while ((m = regex.exec(text)) !== null) {
        if (m[0].length === 0) {
            regex.lastIndex++;
            if (regex.lastIndex > text.length) break;
            continue;
        }
        out += escapeText(text.slice(last, m.index)) + '<mark>' + escapeText(m[0]) + '</mark>';
        last = m.index + m[0].length;
    }
    return out + escapeText(text.slice(last));
}

let renderQueued = false;
let lastRenderKey = '';

function renderLines(force) {
    const displayed = viewerState.displayed;
    const total = displayed ? displayed.length : viewerState.lines.length;
    viewerSpacer.style.height = (total * LINE_HEIGHT) + 'px';

    const scrollTop = viewerBody.scrollTop;
    const height = viewerBody.clientHeight || 600;
    const start = Math.max(0, Math.floor(scrollTop / LINE_HEIGHT) - OVERSCAN);
    const end = Math.min(total, Math.ceil((scrollTop + height) / LINE_HEIGHT) + OVERSCAN);
    const currentLine = viewerState.current >= 0 ? viewerState.matchLines[viewerState.current] : -1;

    const key = `${start}:${end}:${currentLine}`;
    if (!force && key === lastRenderKey) return;
    lastRenderKey = key;

    const html = [];
    for (let pos = start; pos < end; pos++) {
        const lineNo = displayed ? displayed[pos] : pos;
        const full = viewerState.lines[lineNo];
        const text = full.length > MAX_RENDER_CHARS ? full.slice(0, MAX_RENDER_CHARS) : full;
        const cls = 'vline' + (lineNo === currentLine ? ' current' : '');
        html.push(
            `<div class="${cls}"><span class="ln">${lineNo + 1}</span><span class="lt">` +
            highlightLine(text, viewerState.regex) +
            (full.length > MAX_RENDER_CHARS
                ? `<span class="trunc"> … (長い行のため残り ${(full.length - MAX_RENDER_CHARS).toLocaleString()} 文字を省略。コピーで全文を取得できます)</span>`
                : '') +
            '</span></div>'
        );
    }
    viewerLines.style.transform = `translateY(${start * LINE_HEIGHT}px)`;
    viewerLines.innerHTML = html.join('');

    // 行が無いときの案内（エラー表示など他のメッセージは上書きしない）
    const autoMessages = ['一致する行はありません', '（空のファイル）'];
    const status = viewerStatus.textContent;
    if (total === 0 && viewerState.bytes && (status === '' || autoMessages.includes(status))) {
        viewerStatus.textContent = displayed ? autoMessages[0] : autoMessages[1];
    } else if (total > 0 && autoMessages.includes(status)) {
        viewerStatus.textContent = '';
    }
}

viewerBody.addEventListener('scroll', () => {
    if (renderQueued) return;
    renderQueued = true;
    requestAnimationFrame(() => {
        renderQueued = false;
        renderLines(false);
    });
});

window.addEventListener('resize', () => {
    if (viewerDialog.style.display !== 'none') renderLines(true);
});

// ---------- イベント ----------

let searchTimer = null;
viewerSearch.addEventListener('input', () => {
    clearTimeout(searchTimer);
    searchTimer = setTimeout(() => {
        searchTimer = null;
        runSearch(false);
    }, 200);
});

viewerSearch.addEventListener('keydown', (e) => {
    if (e.key !== 'Enter' || e.isComposing) return; // IME 変換確定の Enter は無視
    e.preventDefault();
    if (searchTimer) {
        // 入力直後でまだ検索していなければ、まず検索だけ実行（最初の一致へ移動）
        clearTimeout(searchTimer);
        searchTimer = null;
        runSearch(false);
        return;
    }
    moveMatch(e.shiftKey ? -1 : 1);
});

viewerPrevBtn.addEventListener('click', () => moveMatch(-1));
viewerNextBtn.addEventListener('click', () => moveMatch(1));
viewerFilter.addEventListener('change', () => {
    viewerBody.scrollTop = 0;
    runSearch(true);
});
viewerCase.addEventListener('change', () => runSearch(true));
viewerRegex.addEventListener('change', () => runSearch(true));
viewerEncoding.addEventListener('change', () => {
    viewerStatus.textContent = '';
    loadText();
});

viewerJsonBtn.addEventListener('click', () => {
    if (!viewerState.bytes) return;
    viewerStatus.textContent = '';
    viewerState.jsonMode = !viewerState.jsonMode;
    viewerBody.scrollTop = 0;
    applyTextMode();
});

viewerCopyBtn.addEventListener('click', async () => {
    const lines = viewerState.displayed
        ? viewerState.displayed.map(i => viewerState.lines[i])
        : viewerState.lines;
    try {
        await navigator.clipboard.writeText(lines.join('\n'));
        viewerStatus.textContent = `${lines.length.toLocaleString()} 行をコピーしました`;
    } catch (e) {
        viewerStatus.textContent = '⚠️ コピーに失敗しました: ' + e.message;
    }
});

viewerDownloadBtn.addEventListener('click', () => {
    if (viewerState.index >= 0) downloadFile(viewerState.index);
});

viewerCloseBtn.addEventListener('click', closeViewer);

// 背景クリックで閉じる
viewerDialog.addEventListener('click', (e) => {
    if (e.target === viewerDialog) closeViewer();
});

document.addEventListener('keydown', (e) => {
    if (viewerDialog.style.display === 'none') return;
    if (e.key === 'Escape') {
        e.preventDefault();
        closeViewer();
    } else if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 'f') {
        // 仮想スクロールのためブラウザの検索では全文を探せない → ビュアーの検索欄へ
        e.preventDefault();
        viewerSearch.focus();
        viewerSearch.select();
    } else if (e.key === 'F3') {
        e.preventDefault();
        moveMatch(e.shiftKey ? -1 : 1);
    }
});


// =====================================================================
// PDF ビュアー
// ブラウザ内蔵の PDF ビューアで、メモリ上の Blob を直接表示する。
// =====================================================================

const pdfDialog = document.getElementById('pdfDialog');
const pdfTitle = document.getElementById('pdfTitle');
const pdfMeta = document.getElementById('pdfMeta');
const pdfFrame = document.getElementById('pdfFrame');
const pdfCloseBtn = document.getElementById('pdfCloseBtn');
const pdfNewTabBtn = document.getElementById('pdfNewTabBtn');
const pdfDownloadBtn = document.getElementById('pdfDownloadBtn');

let pdfState = { index: -1, url: null };

// ファイル種別に応じたビュアーを開く
function openFile(index) {
    const file = extractedFiles[index];
    if (!file) return;
    if (file.kind === 'pdf') {
        openPdfViewer(index);
        return Promise.resolve();
    }
    if (file.kind === 'docx' || file.kind === 'sheet' || file.kind === 'pptx') {
        return openOfficeViewer(index);
    }
    return openViewer(index);
}

function openPdfViewer(index) {
    const file = extractedFiles[index];
    if (!file) return;
    releasePdfUrl();
    // ZIP から取り出した Blob には MIME タイプが無いので付け直す
    const pdfBlob = new Blob([file.blob], { type: 'application/pdf' });
    pdfState = { index, url: URL.createObjectURL(pdfBlob) };
    pdfTitle.textContent = file.name;
    pdfMeta.textContent = `${formatFileSize(file.size)} ・ PDF`;
    pdfFrame.src = pdfState.url;
    pdfDialog.style.display = 'flex';
    document.body.style.overflow = 'hidden';
    pdfCloseBtn.focus();
}

function closePdfViewer() {
    pdfDialog.style.display = 'none';
    document.body.style.overflow = '';
    pdfFrame.src = 'about:blank';
    releasePdfUrl();
}

function releasePdfUrl() {
    if (pdfState.url) {
        URL.revokeObjectURL(pdfState.url);
        pdfState.url = null;
    }
}

pdfCloseBtn.addEventListener('click', closePdfViewer);

pdfNewTabBtn.addEventListener('click', () => {
    if (pdfState.url) window.open(pdfState.url, '_blank', 'noopener');
});

pdfDownloadBtn.addEventListener('click', () => {
    if (pdfState.index >= 0) downloadFile(pdfState.index);
});

pdfDialog.addEventListener('click', (e) => {
    if (e.target === pdfDialog) closePdfViewer();
});

document.addEventListener('keydown', (e) => {
    if (pdfDialog.style.display !== 'none' && e.key === 'Escape') {
        e.preventDefault();
        closePdfViewer();
    }
});
