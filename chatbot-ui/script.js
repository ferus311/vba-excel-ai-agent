window.onerror = function (message, url, line) {
    // Ghi chú lỗi âm thầm xuống logBox thay vì văng popup lên mặt người dùng
    var logBox = document.getElementById('logBox');
    if (logBox) {
        logBox.innerHTML +=
            '-> [Hệ thống chặn 1 popup lỗi ngầm]: ' + message + '<br>';
        logBox.scrollTop = logBox.scrollHeight;
    }

    // Lệnh True này là chìa khóa để chặn popup báo lỗi của Windows
    return true;
};

var bridgeSheetName = 'AI_BRIDGE';
var workbookName = 'ai-agent.xlsm';
var workbookPath = '';
var isSending = false;
var chatGPTAddinNameHint = 'chatgpt';
var chatGPTAddinPath = '';

workbookPath = getQueryParam('wb');
chatGPTAddinPath = normalizeWorkbookPath(getQueryParam('addin'));
if (workbookPath !== '') {
    workbookPath = normalizeWorkbookPath(workbookPath);
    workbookName = getFileNameFromPath(workbookPath) || workbookName;
}

function sendMessage() {
    if (isSending) return;

    var inputElement = document.getElementById('userInput');
    var text = inputElement.value.trim();

    if (text === '') return;

    // 1. Render user message
    appendMessage(text, 'user-msg');
    inputElement.value = ''; // Clear input box

    // 2. Show typing indicator
    var typingInd = document.getElementById('typingIndicator');
    typingInd.style.display = 'block';
    isSending = true;
    setInputEnabled(false);

    // Scroll to the latest message
    scrollToBottom();
    forceUiPaint();

    // 3. Delay slightly so HTA/IE can paint before synchronous VBA call
    setTimeout(function () {
        setTimeout(function () {
            var result = requestAIFromExcel(text);
            typingInd.style.display = 'none';
            isSending = false;
            setInputEnabled(true);

            if (result.ok) {
                appendMessage(result.message, 'ai-msg');
            } else {
                appendMessage('Error: ' + result.message, 'ai-msg error-msg');
            }
        }, 30);
    }, 0);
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
    button.disabled = !enabled;

    if (enabled) {
        input.focus();
    }
}

function appendMessage(text, className) {
    var historyElement = document.getElementById('chatHistory');
    var rowDiv = document.createElement('div');
    var msgDiv = document.createElement('div');
    var isUserMessage = className.indexOf('user-msg') >= 0;

    rowDiv.className = isUserMessage
        ? 'message-row user-row'
        : 'message-row ai-row';
    msgDiv.className =
        'message ' + className + (isUserMessage ? ' no-anim' : '');
    msgDiv.innerText = text;

    rowDiv.appendChild(msgDiv);
    historyElement.appendChild(rowDiv);
    scrollToBottom();
}

function scrollToBottom() {
    var historyElement = document.getElementById('chatHistory');
    historyElement.scrollTop = historyElement.scrollHeight + 200;
}

function requestAIFromExcel(promptText) {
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

        bridgeSheet.Range('A1').Value = reqId;
        bridgeSheet.Range('A2').Value = promptText;
        bridgeSheet.Range('A3').Value = 'pending';
        bridgeSheet.Range('A4').Value = '';
        bridgeSheet.Range('A5').Value = '';

        excel.Run("'" + wb.Name + "'!AI_ProcessBridgeRequest");

        var status = String(bridgeSheet.Range('A3').Value || '').toLowerCase();
        var responseText = String(bridgeSheet.Range('A4').Value || '');
        var errorText = String(bridgeSheet.Range('A5').Value || '');

        if (status === 'done' && responseText !== '') {
            return { ok: true, message: responseText };
        }

        return {
            ok: false,
            message:
                errorText !== ''
                    ? errorText
                    : 'VBA did not return data. Check API key and macro setup.',
        };
    } catch (err) {
        return {
            ok: false,
            message:
                'Unable to call Excel/VBA from HTA. Details: ' + err.message,
        };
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

    // CASE 3: Create New Instance and Open Path
    if (workbookPath !== '') {
        debugLog('CASE 3: Creating NEW Excel instance and opening file...');
        try {
            excel = new ActiveXObject('Excel.Application');
            wb = excel.Workbooks.Open(workbookPath);

            // Load Add-in
            if (chatGPTAddinPath !== '') {
                try {
                    excel.Workbooks.Open(chatGPTAddinPath);
                    debugLog('-> Add-in loaded successfully.');
                } catch (e) {
                    debugLog(
                        '-> Add-in load error (Skipped): ' + (e.message || '')
                    );
                }
            }

            debugLog('=> CASE 3 SUCCESS!');
            return { excel: excel, wb: wb };
        } catch (err3) {
            debugLog(
                '-> CASE 3 FILE OPEN ERROR: ' +
                    (err3.message || 'Unknown error')
            );
        }
    }

    // CASE 4: Final Fallback
    debugLog(
        'CASE 4: Final fallback - Creating Excel and getting ActiveWorkbook...'
    );
    try {
        excel = new ActiveXObject('Excel.Application');
        if (excel && excel.ActiveWorkbook) {
            wb = excel.ActiveWorkbook;
            debugLog('=> CASE 4 SUCCESS!');
            return { excel: excel, wb: wb };
        }
    } catch (err4) {
        debugLog('-> CASE 4 FAILED.');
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
    if (event.keyCode === 13) {
        sendMessage();
    }
}
