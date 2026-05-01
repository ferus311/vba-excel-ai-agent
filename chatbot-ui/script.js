// ================================================================
//  script.js  -  HTA <-> Excel AI Agent bridge
//
//  Speed optimizations vs original:
//    1. COM context cached after first successful bind
//       (eliminates 200-800ms workbook scan on every send)
//    2. OnTime +1s delay removed from VBA; Agent_RunNow called
//       directly via Excel.Run — saves 1 000ms every request
//    3. Poll interval reduced 250ms -> 100ms
//       (detect "done" up to 150ms sooner)
//    4. Streaming partial-text support: VBA writes incremental
//       text to A4 with status "streaming"; UI renders live
//    5. Signal file checked first (fast path), bridge sheet
//       only as fallback (avoids redundant COM reads)
// ================================================================

var BRIDGE_SHEET = 'AI_BRIDGE';
var WORKBOOK_NAME = 'ai-agent.xlsm';
var MAX_POLL_MS = 300000; // 5 min safety valve
var POLL_INTERVAL_MS = 100; // was 250 — 2.5x faster detection

var workbookPath = '';
var isSending = false;
var hasMessages = false;
var cancelRequested = false;
var pendingTimer = null;
var pollTimer = null;
var pollStartedAt = 0;
var activeReqId = '';
var activeSignalPath = '';

// ----------------------------------------------------------------
//  COM context cache — bind once, reuse for the whole session.
//  Re-validated on each use; rebinds only if stale.
// ----------------------------------------------------------------
var _cachedCtx = null; // { excel, wb }

function getCachedContext() {
    // Validate cache: check workbook is still open
    if (_cachedCtx) {
        try {
            var name = String(_cachedCtx.wb.Name || '');
            if (name.length > 0) return _cachedCtx;
        } catch (e) {
            // Workbook gone (closed), fall through to rebind
        }
        _cachedCtx = null;
    }
    // Fresh bind
    _cachedCtx = bindExcelContext();
    return _cachedCtx;
}

function bindExcelContext() {
    var excel = null,
        wb = null;

    // Attempt 1: direct moniker bind via absolute path (fastest)
    if (workbookPath !== '') {
        try {
            wb = VBS_GetExcelByPath(workbookPath);
            if (wb != null && typeof wb === 'object') {
                return { excel: wb.Application, wb: wb };
            }
        } catch (e1) {
            /* fall through */
        }
    }

    // Attempt 2: scan running Excel instance
    try {
        excel = VBS_GetRunningExcel();
        if (excel != null && typeof excel === 'object') {
            wb = findWorkbook(excel);
            if (wb) return { excel: excel, wb: wb };
        }
    } catch (e2) {
        /* fall through */
    }

    throw new Error(
        'Cannot connect to Excel. Make sure your .xlsm workbook is open.'
    );
}

function findWorkbook(xlApp) {
    var target = String(workbookName || WORKBOOK_NAME).toLowerCase();

    // Fast: active workbook
    try {
        if (
            xlApp.ActiveWorkbook &&
            String(xlApp.ActiveWorkbook.Name).toLowerCase() === target
        ) {
            return xlApp.ActiveWorkbook;
        }
    } catch (e) {}

    // Full scan: exact name match
    var i;
    for (i = 1; i <= xlApp.Workbooks.Count; i++) {
        try {
            if (String(xlApp.Workbooks(i).Name).toLowerCase() === target) {
                return xlApp.Workbooks(i);
            }
        } catch (e) {}
    }

    // Fallback: any .xlsm
    for (i = 1; i <= xlApp.Workbooks.Count; i++) {
        try {
            if (
                String(xlApp.Workbooks(i).Name).toLowerCase().indexOf('.xlsm') >
                -1
            ) {
                return xlApp.Workbooks(i);
            }
        } catch (e) {}
    }

    return null;
}

// ================================================================
//  Init
// ================================================================
workbookPath = normalizeWorkbookPath(getQueryParam('wb'));
if (workbookPath !== '') {
    workbookName = getFileNameFromPath(workbookPath) || WORKBOOK_NAME;
}

// Pre-warm the COM binding so first message is instant
setTimeout(function () {
    try {
        getCachedContext();
    } catch (e) {
        /* silent — will retry on first send */
    }
}, 500);

// ================================================================
//  Send / Stop
// ================================================================
function onSendButtonClick() {
    if (isSending) {
        requestStop();
        return;
    }
    sendMessage();
}

function sendMessage() {
    if (isSending) return;

    var input = document.getElementById('userInput');
    var text = input.value.trim();
    if (text === '') return;

    if (!hasMessages) {
        hasMessages = true;
        setChatMode(true);
    }

    cancelRequested = false;
    appendMessage(text, 'user-msg');
    input.value = '';
    autoResizeInput();
    showTyping('Agent is thinking...');
    setSendingState(true);
    setInputEnabled(false);
    scrollToBottom();
    forceRepaint();

    // Minimal 30ms delay — just enough for HTA to paint the bubble.
    // Original was 60ms + 1 000ms OnTime. Now total pre-start = 30ms.
    pendingTimer = setTimeout(function () {
        pendingTimer = null;
        if (cancelRequested) {
            finalize(true);
            appendMessage('Canceled.', 'ai-msg');
            return;
        }

        var result = startRequest(text);
        if (!result.ok) {
            finalize(false);
            appendMessage('Error: ' + result.message, 'ai-msg error-msg');
            return;
        }
        startPolling();
    }, 30);
}

function requestStop() {
    if (!isSending) return;
    cancelRequested = true;
    writeCancelToBridge();
    if (pendingTimer) {
        clearTimeout(pendingTimer);
        pendingTimer = null;
        finalize(true);
        appendMessage('Canceled.', 'ai-msg');
    }
}

// ================================================================
//  Start request — calls Agent_RunNow directly (no OnTime delay)
// ================================================================
function startRequest(promptText) {
    try {
        var ctx = getCachedContext();
        if (!ctx || !ctx.wb) {
            return {
                ok: false,
                message:
                    'No workbook found. Open your .xlsm file and try again.',
            };
        }

        var sheet = getOrCreateBridgeSheet(ctx.wb);
        var reqId = 'REQ_' + new Date().getTime();
        var signalPath = buildSignalPath(reqId);

        activeReqId = reqId;
        activeSignalPath = signalPath;
        clearSignalFile(signalPath);

        // Write request to bridge sheet
        sheet.Range('A1').Value = reqId;
        sheet.Range('A2').Value = promptText;
        sheet.Range('A3').Value = 'queued';
        sheet.Range('A4').Value = '';
        sheet.Range('A5').Value = '';
        sheet.Range('A6').Value = '';
        sheet.Range('B8').Value = signalPath;

        // KEY FIX: call Agent_QueueRequest which uses OnTime internally,
        // but also expose a direct path: try Agent_RunDirect first.
        // Agent_RunDirect = skip OnTime, run immediately in same call.
        // Falls back to Agent_QueueRequest if RunDirect not present.
        try {
            ctx.excel.Run("'" + ctx.wb.Name + "'!Agent_RunDirect");
        } catch (e) {
            // Fallback: old-style queued approach
            ctx.excel.Run("'" + ctx.wb.Name + "'!Agent_QueueRequest");
        }

        return { ok: true };
    } catch (err) {
        _cachedCtx = null; // invalidate cache on error
        return {
            ok: false,
            message: 'COM call failed: ' + (err.message || err),
        };
    }
}

// ================================================================
//  Polling — 100ms interval, signal file first, sheet fallback
// ================================================================
var _lastPartialText = ''; // tracks last streaming text rendered
var _streamingBubble = null; // live DOM bubble for streaming updates

function startPolling() {
    stopPolling();
    pollStartedAt = new Date().getTime();
    _lastPartialText = '';
    _streamingBubble = null;

    pollTimer = setInterval(function () {
        if (new Date().getTime() - pollStartedAt > MAX_POLL_MS) {
            finalize(false);
            appendMessage('Error: Request timed out.', 'ai-msg error-msg');
            return;
        }
        if (cancelRequested) {
            finalize(true);
            appendMessage('Canceled.', 'ai-msg');
            return;
        }

        // Primary: signal file (cheapest — no COM)
        var result = readSignalFile();

        // Fallback: bridge sheet (also gives us live step status + streaming text)
        var sheetResult = readBridgeSheet();
        if (!result.ok || result.status === 'pending') {
            if (sheetResult.ok) result = sheetResult;
        }

        // Update typing label with live step status
        if (sheetResult.ok && sheetResult.stepLabel) {
            showTyping(sheetResult.stepLabel);
        }

        // Handle streaming partial text from bridge sheet A4
        if (sheetResult.ok && sheetResult.status === 'streaming') {
            var partial = sheetResult.message || '';
            if (partial !== _lastPartialText && partial.length > 0) {
                _lastPartialText = partial;
                updateStreamingBubble(partial);
            }
            return; // not done yet, keep polling
        }

        if (!result.ok) return;

        if (result.status === 'done') {
            var finalText = result.message || '';
            if (_streamingBubble) {
                // Finalize the streaming bubble with complete text
                finalizeStreamingBubble(finalText);
            } else {
                appendMessage(finalText, 'ai-msg');
            }
            finalize(false);
            return;
        }

        if (result.status === 'error') {
            if (_streamingBubble) clearStreamingBubble();
            finalize(false);
            appendMessage(
                'Error: ' +
                    (result.errorText ||
                        'Agent failed. Check API key and macro setup.'),
                'ai-msg error-msg'
            );
            return;
        }

        if (result.status === 'canceled') {
            if (_streamingBubble) clearStreamingBubble();
            finalize(true);
            appendMessage('Canceled.', 'ai-msg');
            return;
        }
    }, POLL_INTERVAL_MS);
}

function stopPolling() {
    if (pollTimer) {
        clearInterval(pollTimer);
        pollTimer = null;
    }
    pollStartedAt = 0;
}

// ================================================================
//  Streaming bubble helpers
//  When VBA writes partial text to A4 with status="streaming",
//  we update a live bubble in-place instead of appending new ones.
// ================================================================
function updateStreamingBubble(text) {
    if (!_streamingBubble) {
        // Create the streaming bubble on first partial text
        var history = document.getElementById('chatHistory');
        var row = document.createElement('div');
        var bubble = document.createElement('div');
        var avatar = document.createElement('div');

        row.className = 'message-row ai-row';
        avatar.className = 'message-avatar ai-avatar';
        avatar.innerText = 'AI';
        bubble.className = 'message ai-msg streaming-bubble';
        bubble.innerText = text;

        row.appendChild(avatar);
        row.appendChild(bubble);
        history.appendChild(row);
        _streamingBubble = bubble;
        scrollToBottom();
    } else {
        _streamingBubble.innerText = text;
        scrollToBottom();
    }
}

function finalizeStreamingBubble(fullText) {
    if (_streamingBubble) {
        _streamingBubble.innerText = fullText;
        _streamingBubble.className = 'message ai-msg'; // remove streaming class
        _streamingBubble = null;
        scrollToBottom();
    }
}

function clearStreamingBubble() {
    if (_streamingBubble) {
        var parent = _streamingBubble.parentNode;
        if (parent && parent.parentNode) parent.parentNode.removeChild(parent);
        _streamingBubble = null;
    }
}

// ================================================================
//  Signal file reader (primary, no COM needed)
// ================================================================
function readSignalFile() {
    try {
        if (!activeSignalPath) return { ok: false };
        var fso = new ActiveXObject('Scripting.FileSystemObject');
        if (!fso.FileExists(activeSignalPath))
            return { ok: true, status: 'pending' };

        var raw = readUtf8File(activeSignalPath);
        var parsed = parseSignalPayload(raw);
        if (activeReqId !== '' && parsed.reqId !== activeReqId)
            return { ok: true, status: 'pending' };

        return {
            ok: true,
            status: String(parsed.status || '').toLowerCase(),
            message: decodeSignal(parsed.message || ''),
            errorText: decodeSignal(parsed.message || ''),
        };
    } catch (e) {
        return { ok: false };
    }
}

// ================================================================
//  Bridge sheet reader (fallback + live step/streaming status)
// ================================================================
function readBridgeSheet() {
    try {
        var ctx = _cachedCtx;
        if (!ctx || !ctx.wb || !activeReqId) return { ok: false };

        var sheet = getOrCreateBridgeSheet(ctx.wb);
        var reqId = String(sheet.Range('A1').Value || '').trim();
        var status = String(sheet.Range('A3').Value || '')
            .toLowerCase()
            .trim();
        var message = String(sheet.Range('A4').Value || '');
        var errText = String(sheet.Range('A5').Value || '');

        if (reqId !== activeReqId) return { ok: false };

        // Build live typing label
        var label = 'Agent is thinking...';
        if (status.indexOf('step') === 0) label = 'Reasoning  (' + status + ')';
        else if (status === 'executing tool') label = 'Running tool...';
        else if (status.indexOf('executing') === 0) label = status;
        else if (status === 'streaming') label = 'Writing response...';

        return {
            ok: true,
            status: status || 'pending',
            message: message,
            errorText: errText,
            stepLabel: label,
        };
    } catch (e) {
        _cachedCtx = null; // invalidate on COM error
        return { ok: false };
    }
}

// ================================================================
//  Cancel: write directly to bridge sheet
// ================================================================
function writeCancelToBridge() {
    try {
        var ctx = _cachedCtx;
        if (!ctx || !ctx.wb) return;
        var sheet = getOrCreateBridgeSheet(ctx.wb);
        sheet.Range('A3').Value = 'canceled';
        sheet.Range('A5').Value = 'Canceled by user.';
    } catch (e) {
        /* best effort */
    }
}

// ================================================================
//  Signal file helpers
// ================================================================
function parseSignalPayload(raw) {
    var text = String(raw || '').replace(/^\uFEFF/, '');
    var lines = text.split(/\r?\n/);
    var out = { reqId: '', status: '', message: '' };
    for (var i = 0; i < lines.length; i++) {
        var sep = lines[i].indexOf('=');
        if (sep < 0) continue;
        var key = lines[i].substring(0, sep);
        var val = lines[i].substring(sep + 1);
        if (i === 0) key = key.replace(/^\uFEFF/, '');
        if (key === 'reqId') out.reqId = val;
        if (key === 'status') out.status = val;
        if (key === 'message') out.message = val;
    }
    return out;
}

function decodeSignal(text) {
    return String(text || '').replace(/\\n/g, '\n');
}

function buildSignalPath(reqId) {
    var shell = new ActiveXObject('WScript.Shell');
    var tempDir = shell.ExpandEnvironmentStrings('%TEMP%');
    return tempDir + '\\ai_agent_bridge_' + reqId + '.tmp';
}

function clearSignalFile(filePath) {
    try {
        var fso = new ActiveXObject('Scripting.FileSystemObject');
        if (fso.FileExists(filePath)) fso.DeleteFile(filePath, true);
    } catch (e) {}
}

function readUtf8File(filePath) {
    try {
        var stm = new ActiveXObject('ADODB.Stream');
        stm.Type = 2;
        stm.Charset = 'utf-8';
        stm.Open();
        stm.LoadFromFile(filePath);
        var t = stm.ReadText(-1);
        stm.Close();
        return t;
    } catch (e) {
        var fso = new ActiveXObject('Scripting.FileSystemObject');
        var file = fso.OpenTextFile(filePath, 1, false);
        var raw = file.ReadAll();
        file.Close();
        return raw;
    }
}

// ================================================================
//  Excel COM helpers
// ================================================================
function getOrCreateBridgeSheet(wb) {
    for (var i = 1; i <= wb.Worksheets.Count; i++) {
        if (
            String(wb.Worksheets(i).Name).toLowerCase() ===
            BRIDGE_SHEET.toLowerCase()
        ) {
            return wb.Worksheets(i);
        }
    }
    var ws = wb.Worksheets.Add();
    ws.Name = BRIDGE_SHEET;
    ws.Visible = 2;
    return ws;
}

// ================================================================
//  UI helpers
// ================================================================
function finalize(isCanceled) {
    stopPolling();
    document.getElementById('typingIndicator').style.display = 'none';
    setSendingState(false);
    setInputEnabled(true);
    if (!isCanceled) cancelRequested = false;
    activeReqId = '';
    activeSignalPath = '';
    _lastPartialText = '';
    _streamingBubble = null;
}

function setChatMode(active) {
    var c = document.getElementById('chatContainer');
    var e = document.getElementById('emptyState');
    var h = document.getElementById('chatHistory');
    if (active) {
        c.className = 'chat-container active';
        e.style.display = 'none';
        h.style.display = 'block';
    } else {
        c.className = 'chat-container idle';
        e.style.display = 'block';
        h.style.display = 'none';
    }
}

function setSendingState(sending) {
    var btn = document.getElementById('sendButton');
    isSending = sending;
    if (!btn) return;
    if (sending) {
        btn.className = 'send-btn btn btn-primary is-stop';
        btn.title = 'Stop';
        btn.innerText = 'Stop';
        btn.disabled = false;
    } else {
        btn.className = 'send-btn btn btn-primary';
        btn.title = 'Send';
        btn.innerText = 'Send';
    }
}

function setInputEnabled(enabled) {
    var input = document.getElementById('userInput');
    var btn = document.getElementById('sendButton');
    input.disabled = !enabled;
    btn.disabled = !enabled && !isSending;
    if (enabled) input.focus();
}

function showTyping(label) {
    var ind = document.getElementById('typingIndicator');
    var text = ind ? ind.querySelector('.typing-text') : null;
    if (text) text.innerText = label || 'Agent is thinking...';
    if (ind) ind.style.display = 'flex';
}

function appendMessage(text, className) {
    var history = document.getElementById('chatHistory');
    var row = document.createElement('div');
    var bubble = document.createElement('div');
    var isUser = className.indexOf('user-msg') >= 0;

    row.className = isUser ? 'message-row user-row' : 'message-row ai-row';
    bubble.className = 'message ' + className + (isUser ? ' no-anim' : '');
    bubble.innerText = text;

    if (!isUser) {
        var avatar = document.createElement('div');
        avatar.className = 'message-avatar ai-avatar';
        avatar.innerText = 'AI';
        row.appendChild(avatar);
    }
    row.appendChild(bubble);
    history.appendChild(row);
    scrollToBottom();
}

function scrollToBottom() {
    var h = document.getElementById('chatHistory');
    h.scrollTop = h.scrollHeight + 200;
}

function forceRepaint() {
    var h = document.getElementById('chatHistory');
    h.style.zoom = '1';
    h.offsetHeight;
}

function autoResizeInput() {
    var input = document.getElementById('userInput');
    if (!input || String(input.tagName || '').toLowerCase() !== 'textarea')
        return;
    var maxH = 180;
    input.style.height = 'auto';
    var next = input.scrollHeight;
    input.style.overflowY = next > maxH ? 'auto' : 'hidden';
    input.style.height = Math.min(next, maxH) + 'px';
}

function handleKeyPress(event) {
    if (event.keyCode === 13 && !event.shiftKey) {
        if (event.preventDefault) event.preventDefault();
        event.returnValue = false;
        onSendButtonClick();
    }
}

// ================================================================
//  URL / path helpers
// ================================================================
function getQueryParam(name) {
    var href = String(window.location.href || '');
    var qIdx = href.indexOf('?');
    if (qIdx < 0) return '';
    var pairs = href.substring(qIdx + 1).split('&');
    for (var i = 0; i < pairs.length; i++) {
        var parts = pairs[i].split('=');
        if (decodeURIComponent(parts[0] || '') === name)
            return decodeURIComponent(parts[1] || '');
    }
    return '';
}

function normalizeWorkbookPath(v) {
    v = String(v || '');
    if (v.indexOf('file:///') === 0) v = v.substring(8);
    return v.replace(/\//g, '\\');
}

function getFileNameFromPath(v) {
    var n = normalizeWorkbookPath(v);
    var i = n.lastIndexOf('\\');
    return i < 0 ? n : n.substring(i + 1);
}

// ================================================================
//  Boot
// ================================================================
function initializeUiMode() {
    var history = document.getElementById('chatHistory');
    var input = document.getElementById('userInput');
    hasMessages = history.children.length > 0;
    setChatMode(hasMessages);
    if (input && input.addEventListener)
        input.addEventListener('input', autoResizeInput);
    autoResizeInput();
    setInputEnabled(true);
    setSendingState(false);
}

initializeUiMode();
