// window.onerror = function (message, url, line) {
//     // Ghi chú lỗi âm thầm xuống logBox thay vì văng popup lên mặt người dùng
//     var logBox = document.getElementById('logBox');
//     if (logBox) {
//         logBox.innerHTML +=
//             '-> [Hệ thống chặn 1 popup lỗi ngầm]: ' + message + '<br>';
//         logBox.scrollTop = logBox.scrollHeight;
//     }

//     // Lệnh True này là chìa khóa để chặn popup báo lỗi của Windows
//     return true;
// };

var bridgeSheetName = 'AI_BRIDGE';
var workbookName = 'ai-agent.xlsm';
var workbookPath = '';
var isSending = false;
var hasMessages = false;
var cancelRequested = false;
var pendingRequestTimer = null;
var pollTimer = null;
var activeRequestId = '';
var activeExcelContext = null;
var activeSignalPath = '';
var chatGPTAddinNameHint = 'chatgpt';
var chatGPTAddinPath = '';

workbookPath = getQueryParam('wb');
chatGPTAddinPath = normalizeWorkbookPath(getQueryParam('addin'));
if (workbookPath !== '') {
    workbookPath = normalizeWorkbookPath(workbookPath);
    workbookName = getFileNameFromPath(workbookPath) || workbookName;
}

function onSendButtonClick() {
    if (isSending) {
        requestStop();
        return;
    }

    sendMessage();
}

function sendMessage() {
    if (isSending) return;

    var inputElement = document.getElementById('userInput');
    var text = inputElement.value.trim();

    if (text === '') return;

    if (!hasMessages) {
        hasMessages = true;
        setChatMode(true);
    }

    cancelRequested = false;

    // 1. Render user message
    appendMessage(text, 'user-msg');
    inputElement.value = ''; // Clear input box
    autoResizeInput();

    // 2. Show typing indicator
    var typingInd = document.getElementById('typingIndicator');
    typingInd.style.display = 'flex';
    setSendingState(true);
    setInputEnabled(false);

    // Scroll to the latest message
    scrollToBottom();
    forceUiPaint();

    // 3. Delay slightly so HTA/IE can paint before queue call
    pendingRequestTimer = setTimeout(function () {
        pendingRequestTimer = null;

        if (cancelRequested) {
            finalizeRequestState(true);
            appendMessage('Canceled.', 'ai-msg');
            return;
        }

        var startResult = startAIRequest(text);
        if (!startResult.ok) {
            finalizeRequestState(false);
            appendMessage('Error: ' + startResult.message, 'ai-msg error-msg');
            return;
        }

        startPollingResponse();
    }, 60);
}

function requestStop() {
    if (!isSending) return;

    cancelRequested = true;

    markBridgeCanceled();

    if (pendingRequestTimer) {
        clearTimeout(pendingRequestTimer);
        pendingRequestTimer = null;
        finalizeRequestState(true);
        appendMessage('Canceled.', 'ai-msg');
    }
}

function setSendingState(sending) {
    var button = document.getElementById('sendButton');

    isSending = sending;

    if (!button) return;

    if (sending) {
        button.className = 'send-btn btn btn-primary is-stop';
        button.title = 'Stop';
        button.innerText = 'Stop';
        button.disabled = false;
    } else {
        button.className = 'send-btn btn btn-primary';
        button.title = 'Send';
        button.innerText = 'Send';
    }
}

function finalizeRequestState(isCanceled) {
    var typingInd = document.getElementById('typingIndicator');

    stopPollingResponse();
    typingInd.style.display = 'none';
    setSendingState(false);
    setInputEnabled(true);

    if (!isCanceled) {
        cancelRequested = false;
    }

    activeRequestId = '';
    activeExcelContext = null;
    activeSignalPath = '';
}

function setChatMode(active) {
    var container = document.getElementById('chatContainer');
    var emptyState = document.getElementById('emptyState');
    var historyElement = document.getElementById('chatHistory');

    if (active) {
        container.className = 'chat-container active';
        emptyState.style.display = 'none';
        historyElement.style.display = 'block';
    } else {
        container.className = 'chat-container idle';
        emptyState.style.display = 'block';
        historyElement.style.display = 'none';
    }
}

function forceUiPaint() {
    var historyElement = document.getElementById('chatHistory');
    historyElement.scrollTop = historyElement.scrollHeight;
    // Force layout/repaint for older HTA/IE engines.
    historyElement.style.zoom = '1';
    historyElement.offsetHeight;
}

function setInputEnabled(enabled) {
    var input = document.getElementById('userInput');
    var button = document.getElementById('sendButton');

    input.disabled = !enabled;
    button.disabled = !enabled && !isSending;

    if (enabled) {
        input.focus();
    }
}

function autoResizeInput() {
    var input = document.getElementById('userInput');
    if (!input) return;

    if (String(input.tagName || '').toLowerCase() !== 'textarea') {
        return;
    }

    var maxHeight = 180;
    input.style.height = 'auto';
    var nextHeight = input.scrollHeight;

    if (nextHeight > maxHeight) {
        nextHeight = maxHeight;
        input.style.overflowY = 'auto';
    } else {
        input.style.overflowY = 'hidden';
    }

    input.style.height = nextHeight + 'px';
}

function appendMessage(text, className) {
    var historyElement = document.getElementById('chatHistory');
    var rowDiv = document.createElement('div');
    var msgDiv = document.createElement('div');
    var avatarDiv = null;
    var isUserMessage = className.indexOf('user-msg') >= 0;

    rowDiv.className = isUserMessage
        ? 'message-row user-row'
        : 'message-row ai-row';
    msgDiv.className =
        'message ' + className + (isUserMessage ? ' no-anim' : '');
    msgDiv.innerText = text;

    if (!isUserMessage) {
        avatarDiv = document.createElement('div');
        avatarDiv.className = 'message-avatar ai-avatar';
        avatarDiv.innerText = 'AI';
        rowDiv.appendChild(avatarDiv);
    }

    rowDiv.appendChild(msgDiv);
    historyElement.appendChild(rowDiv);
    scrollToBottom();
}

function scrollToBottom() {
    var historyElement = document.getElementById('chatHistory');
    historyElement.scrollTop = historyElement.scrollHeight + 200;
}

function startAIRequest(promptText) {
    try {
        var excelContext = getExcelContext();
        var excel = excelContext.excel;
        var wb = excelContext.wb;
        if (!wb) {
            return {
                ok: false,
                message:
                    'No suitable workbook was found. Open your .xlsm workbook and try again.',
            };
        }

        var bridgeSheet = getOrCreateBridgeSheet(wb);
        var reqId = 'REQ_' + new Date().getTime();
        var signalPath = buildSignalFilePath(reqId);
        activeRequestId = reqId;
        activeExcelContext = excelContext;
        activeSignalPath = signalPath;

        clearSignalFileIfExists(signalPath);

        bridgeSheet.Range('A1').Value = reqId;
        bridgeSheet.Range('A2').Value = promptText;
        bridgeSheet.Range('A3').Value = 'queued';
        bridgeSheet.Range('A4').Value = '';
        bridgeSheet.Range('A5').Value = '';
        bridgeSheet.Range('B8').Value = signalPath;

        excel.Run("'" + wb.Name + "'!AI_QueueBridgeRequest");

        return { ok: true };
    } catch (err) {
        return {
            ok: false,
            message:
                'Unable to call Excel/VBA from HTA. Details: ' + err.message,
        };
    }
}

function startPollingResponse() {
    stopPollingResponse();

    pollTimer = setInterval(function () {
        var result = readSignalFileStatus();

        if (!result.ok) {
            return;
        }

        if (cancelRequested) {
            finalizeRequestState(true);
            appendMessage('Canceled.', 'ai-msg');
            return;
        }

        if (result.status === 'done') {
            finalizeRequestState(false);
            appendMessage(result.message || '', 'ai-msg');
            return;
        }

        if (result.status === 'error') {
            finalizeRequestState(false);
            appendMessage(
                'Error: ' +
                    (result.errorText ||
                        'VBA did not return data. Check API key and macro setup.'),
                'ai-msg error-msg'
            );
            return;
        }

        if (result.status === 'canceled') {
            finalizeRequestState(true);
            appendMessage('Canceled.', 'ai-msg');
        }
    }, 250);
}

function stopPollingResponse() {
    if (pollTimer) {
        clearInterval(pollTimer);
        pollTimer = null;
    }
}

function readSignalFileStatus() {
    try {
        if (!activeSignalPath) {
            return { ok: false };
        }

        var fso = new ActiveXObject('Scripting.FileSystemObject');
        if (!fso.FileExists(activeSignalPath)) {
            return { ok: true, status: 'pending' };
        }

        var raw = readTextFileUtf8(activeSignalPath);

        var parsed = parseSignalPayload(raw);
        if (activeRequestId !== '' && parsed.reqId !== activeRequestId) {
            return { ok: true, status: 'pending' };
        }

        return {
            ok: true,
            status: String(parsed.status || '').toLowerCase(),
            message: decodeSignalMessage(parsed.message || ''),
            errorText: decodeSignalMessage(parsed.message || ''),
        };
    } catch (e) {
        return { ok: false, message: e.message || 'Polling error' };
    }
}

function parseSignalPayload(rawText) {
    var normalized = String(rawText || '').replace(/^\uFEFF/, '');
    var lines = normalized.split(/\r?\n/);
    var out = { reqId: '', status: '', message: '' };
    var i;

    for (i = 0; i < lines.length; i++) {
        var line = lines[i];
        var sep = line.indexOf('=');
        if (sep < 0) continue;

        var key = line.substring(0, sep);
        var value = line.substring(sep + 1);

        if (i === 0) {
            key = key.replace(/^\uFEFF/, '');
        }

        if (key === 'reqId') out.reqId = value;
        if (key === 'status') out.status = value;
        if (key === 'message') out.message = value;
    }

    return out;
}

function decodeSignalMessage(text) {
    return String(text || '').replace(/\\n/g, '\n');
}

function readTextFileUtf8(filePath) {
    try {
        var stream = new ActiveXObject('ADODB.Stream');
        stream.Type = 2; // adTypeText
        stream.Charset = 'utf-8';
        stream.Open();
        stream.LoadFromFile(filePath);
        var text = stream.ReadText(-1);
        stream.Close();
        return text;
    } catch (e) {
        // Fallback for environments without ADODB stream.
        var fso = new ActiveXObject('Scripting.FileSystemObject');
        var file = fso.OpenTextFile(filePath, 1, false);
        var raw = file.ReadAll();
        file.Close();
        return raw;
    }
}

function buildSignalFilePath(reqId) {
    var shell = new ActiveXObject('WScript.Shell');
    var tempDir = shell.ExpandEnvironmentStrings('%TEMP%');
    return tempDir + '\\\\ai_agent_bridge_' + reqId + '.tmp';
}

function clearSignalFileIfExists(filePath) {
    try {
        var fso = new ActiveXObject('Scripting.FileSystemObject');
        if (fso.FileExists(filePath)) {
            fso.DeleteFile(filePath, true);
        }
    } catch (e) {
        // Ignore cleanup errors.
    }
}

function markBridgeCanceled() {
    try {
        if (!activeExcelContext || !activeExcelContext.wb) return;

        var bridgeSheet = getOrCreateBridgeSheet(activeExcelContext.wb);
        bridgeSheet.Range('A3').Value = 'canceled';
        bridgeSheet.Range('A5').Value = 'Canceled by user.';
    } catch (e) {
        // Ignore best-effort cancel marker failures.
    }
}

function getExcelContext() {
    var excel = null;
    var wb = null;

    // 1. UI Logger Function
    function debugLog(msg) {
        var logBox = document.getElementById('logBox');
        if (logBox) {
            logBox.innerHTML += msg + '<br>';
            logBox.scrollTop = logBox.scrollHeight;
        } else {
            console.log(msg);
        }
    }

    // 2. Strict Workbook Scanner
    function findTargetWorkbookInInstance(xlsApp) {
        var i;
        var targetName = String(workbookName).toLowerCase(); // workbookName = 'ai-agent.xlsm'

        try {
            debugLog(
                '-> Scanning ' +
                    xlsApp.Workbooks.Count +
                    ' workbook(s) in this Excel instance...'
            );

            // Fast check: Is it the ActiveWorkbook?
            if (
                xlsApp.ActiveWorkbook &&
                String(xlsApp.ActiveWorkbook.Name).toLowerCase() === targetName
            ) {
                debugLog('-> [BINGO] Found target exactly at ActiveWorkbook!');
                return xlsApp.ActiveWorkbook;
            }

            // Deep check: Iterate through all open workbooks
            for (i = 1; i <= xlsApp.Workbooks.Count; i++) {
                var currentWb = xlsApp.Workbooks(i);
                var currentName = String(currentWb.Name).toLowerCase();

                if (currentName === targetName) {
                    debugLog(
                        '-> [BINGO] Found target workbook: ' + currentWb.Name
                    );
                    return currentWb;
                }
            }
        } catch (e) {
            debugLog(
                '-> Error scanning workbooks: ' + (e.message || 'Unknown error')
            );
        }

        return null;
    }

    debugLog('--- STARTING EXCEL BINDING PROCESS (VBSCRIPT BRIDGE) ---');

    // CASE 1: Direct Moniker Binding (Absolute Path)
    if (workbookPath !== '') {
        debugLog(
            'CASE 1: Attempting to bind directly to path: ' + workbookPath
        );
        try {
            wb = VBS_GetExcelByPath(workbookPath);
            if (wb != null && typeof wb === 'object') {
                excel = wb.Application;
                debugLog('=> CASE 1 SUCCESS! Bound directly to file.');
                return { excel: excel, wb: wb };
            } else {
                debugLog(
                    '-> CASE 1 Skipped: File closed or OneDrive path is encoded.'
                );
            }
        } catch (err1) {
            var errNum1 = err1.number
                ? '0x' + (err1.number >>> 0).toString(16)
                : 'N/A';
            debugLog(
                '-> CASE 1 ERROR: ' +
                    (err1.message || 'Unknown error') +
                    ' (Code: ' +
                    errNum1 +
                    ')'
            );
        }
    }

    // CASE 2: Running Instance with Strict Filter
    debugLog('CASE 2: Looking for a running Excel instance...');
    try {
        excel = VBS_GetRunningExcel();
        if (excel != null && typeof excel === 'object') {
            debugLog('-> Caught an Excel.Application instance.');

            // Use the strict scanner
            wb = findTargetWorkbookInInstance(excel);

            if (wb) {
                debugLog('=> CASE 2 SUCCESS!');
                return { excel: excel, wb: wb };
            } else {
                debugLog(
                    '-> CASE 2 FAILED: This instance DOES NOT contain [' +
                        workbookName +
                        ']. It might be in another instance.'
                );
            }
        } else {
            debugLog('-> CASE 2 Skipped: No Excel instance registered in ROT.');
        }
    } catch (err2) {
        var errNum2 = err2.number
            ? '0x' + (err2.number >>> 0).toString(16)
            : 'N/A';
        debugLog(
            '-> CASE 2 ERROR: ' +
                (err2.message || 'Unknown error') +
                ' (Code: ' +
                errNum2 +
                ')'
        );
    }

    debugLog('--- ALL CONNECTIONS FAILED ---');
    throw new Error(
        'Unable to connect to Excel. Please check the on-screen logs for details.'
    );
}

function getTargetWorkbook(excel) {
    var i;

    if (workbookPath !== '') {
        for (i = 1; i <= excel.Workbooks.Count; i++) {
            if (
                normalizeWorkbookPath(
                    String(excel.Workbooks(i).FullName || '')
                ).toLowerCase() === workbookPath.toLowerCase()
            ) {
                return excel.Workbooks(i);
            }
        }
    }

    // 1) Prefer workbook name configured in this file
    for (i = 1; i <= excel.Workbooks.Count; i++) {
        if (
            String(excel.Workbooks(i).Name).toLowerCase() ===
            workbookName.toLowerCase()
        ) {
            return excel.Workbooks(i);
        }
    }

    // 2) Fallback: pick the active macro-enabled workbook
    for (i = 1; i <= excel.Workbooks.Count; i++) {
        if (
            String(excel.Workbooks(i).Name).toLowerCase().indexOf('.xlsm') > -1
        ) {
            return excel.Workbooks(i);
        }
    }

    // 3) Last fallback: active workbook if available
    if (excel.ActiveWorkbook) {
        return excel.ActiveWorkbook;
    }

    return null;
}

function normalizeWorkbookPath(pathValue) {
    var v = String(pathValue || '');

    if (v.indexOf('file:///') === 0) {
        v = v.substring(8);
    }

    v = v.replace(/\//g, '\\');
    return v;
}

function getFileNameFromPath(pathValue) {
    var normalized = normalizeWorkbookPath(pathValue);
    var idx = normalized.lastIndexOf('\\');
    if (idx < 0) return normalized;
    return normalized.substring(idx + 1);
}

function getQueryParam(name) {
    var href = String(window.location.href || '');
    var qIndex = href.indexOf('?');
    if (qIndex < 0) return '';

    var query = href.substring(qIndex + 1);
    var pairs = query.split('&');
    var i;

    for (i = 0; i < pairs.length; i++) {
        var parts = pairs[i].split('=');
        var key = decodeURIComponent(parts[0] || '');
        if (key === name) {
            return decodeURIComponent(parts[1] || '');
        }
    }

    return '';
}

function getOrCreateBridgeSheet(wb) {
    var i;
    for (i = 1; i <= wb.Worksheets.Count; i++) {
        if (
            String(wb.Worksheets(i).Name).toLowerCase() ===
            bridgeSheetName.toLowerCase()
        ) {
            return wb.Worksheets(i);
        }
    }

    var ws = wb.Worksheets.Add();
    ws.Name = bridgeSheetName;
    ws.Visible = 2;
    return ws;
}

// Handle Enter key press
function handleKeyPress(event) {
    if (event.keyCode === 13 && !event.shiftKey) {
        if (event.preventDefault) event.preventDefault();
        event.returnValue = false;
        onSendButtonClick();
    }
}

function initializeUiMode() {
    var historyElement = document.getElementById('chatHistory');
    var input = document.getElementById('userInput');
    hasMessages = historyElement.children.length > 0;
    setChatMode(hasMessages);

    if (input && input.addEventListener) {
        input.addEventListener('input', autoResizeInput);
    }

    autoResizeInput();
    setInputEnabled(true);
    setSendingState(false);
}

initializeUiMode();
