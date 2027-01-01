/**
 * Input: WPS add-in callbacks and user interaction
 * Output: status display and log output
 * Pos: Windows WPS add-in script entry point. If you change this file, update this header and the README in its folder.
 * WPS Claude Assistant - COM bridge edition
 * MCP Server controls it directly over the PowerShell COM interface: WPS
 * @author Laowang
 */

// ==================== Global state ====================
var addonStatus = {
    initialized: false
};

// ==================== ribbon.xml callbacks ====================

function OnAddinLoad(ribbonUI) {
    console.log('[Claude Assistant] Add-in loaded - COM bridge mode');
    addonStatus.initialized = true;
}

function ribbonCheckStatus(control) {
    var statusText = '=== Claude Assistant status ===\n\n';
    statusText += 'Initialised: ' + (addonStatus.initialized ? 'yes' : 'no') + '\n';
    statusText += 'Communication: PowerShell COM bridge\n';
    statusText += 'Note: the MCP Server controls WPS directly over COM. App: WPS\n';

    try {
        if (typeof Application !== 'undefined') {
            statusText += '\n=== WPS information ===\n';
            statusText += 'App: ' + (Application.Name || 'WPS Office') + '\n';
            if (Application.ActiveWorkbook) {
                statusText += 'Current document: ' + Application.ActiveWorkbook.Name + ' (Excel)\n';
                statusText += 'Worksheets: ' + Application.ActiveWorkbook.Sheets.Count + '\n';
            } else if (Application.ActiveDocument) {
                statusText += 'Current document: ' + Application.ActiveDocument.Name + ' (Word)\n';
            } else if (Application.ActivePresentation) {
                statusText += 'Current document: ' + Application.ActivePresentation.Name + ' (PPT)\n';
            }
        }
    } catch (e) {
        statusText += '\nWPS information could not be read: ' + e.message;
    }
    alert(statusText);
}

// ==================== WPS lifecycle functions ====================

function OnAddinNotify(params) {
    console.log('[Claude Assistant] Notification received:', JSON.stringify(params));
}

// ==================== Initialisation ====================
console.log('[Claude Assistant] main.js loaded - COM bridge mode');
