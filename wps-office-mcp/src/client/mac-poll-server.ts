/**
 * Input: WPS commands and HTTP requests
 * Output: polling results (includes the Issue #17 connection check, so pkill does not kill a running WPS)
 * Pos: macOS/Linux polling server, the bridge between the MCP Server and the WPS add-in
 * If you change this file, update this header and the README in its folder.
 * Mac polling server
 *
 * The WPS add-in on Mac cannot start an HTTP server in the sandbox, so the roles are reversed:
 * - MCP Server is the HTTP server (port 58891)
 * - WPS add-in is the HTTP client that polls for commands
 *
 * This is indirect, but it works
 */

import * as http from 'http';
import { exec } from 'child_process';
import * as path from 'path';
import { log } from '../utils/logger';

// Command → app type map (covers every action in the SKILL.md files)
const COMMAND_APP_MAP: Record<string, string> = {
  // ==================== Excel commands ====================
  getActiveWorkbook: 'excel',
  getCellValue: 'excel',
  setCellValue: 'excel',
  getRangeData: 'excel',
  setRangeData: 'excel',
  setFormula: 'excel',
  sortRange: 'excel',
  autoFilter: 'excel',
  createChart: 'excel',
  removeDuplicates: 'excel',
  addCellComment: 'excel',
  addConditionalFormat: 'excel',
  addDataValidation: 'excel',
  autoFitAll: 'excel',
  autoFitColumn: 'excel',
  autoFitRow: 'excel',
  calculateSheet: 'excel',
  cleanData: 'excel',
  clearFormats: 'excel',
  clearRange: 'excel',
  closeWorkbook: 'excel',
  consolidate: 'excel',
  copyFormat: 'excel',
  copyRange: 'excel',
  copySheet: 'excel',
  createNamedRange: 'excel',
  createPivotTable: 'excel',
  createSheet: 'excel',
  createWorkbook: 'excel',
  deleteCellComment: 'excel',
  deleteColumns: 'excel',
  deleteNamedRange: 'excel',
  deleteRows: 'excel',
  deleteSheet: 'excel',
  diagnoseFormula: 'excel',
  fillSeries: 'excel',
  findInSheet: 'excel',
  freezePanes: 'excel',
  getCellComments: 'excel',
  getCellInfo: 'excel',
  getConditionalFormats: 'excel',
  getContext: 'excel',
  getDataValidations: 'excel',
  getFormula: 'excel',
  getNamedRanges: 'excel',
  getOpenWorkbooks: 'excel',
  getSelection: 'excel',
  getSheetList: 'excel',
  groupColumns: 'excel',
  groupRows: 'excel',
  hideColumns: 'excel',
  hideRows: 'excel',
  insertColumns: 'excel',
  insertExcelImage: 'excel',
  insertRows: 'excel',
  lockCells: 'excel',
  mergeCells: 'excel',
  moveSheet: 'excel',
  openWorkbook: 'excel',
  pasteRange: 'excel',
  protectSheet: 'excel',
  protectWorkbook: 'excel',
  refreshLinks: 'excel',
  removeConditionalFormat: 'excel',
  removeDataValidation: 'excel',
  renameSheet: 'excel',
  replaceInSheet: 'excel',
  setArrayFormula: 'excel',
  setBorder: 'excel',
  setCellFormat: 'excel',
  setCellStyle: 'excel',
  setColumnWidth: 'excel',
  setHyperlink: 'excel',
  setNumberFormat: 'excel',
  setPrintArea: 'excel',
  setRowHeight: 'excel',
  showColumns: 'excel',
  showRows: 'excel',
  subtotal: 'excel',
  switchSheet: 'excel',
  switchWorkbook: 'excel',
  textToColumns: 'excel',
  transpose: 'excel',
  unfreezePanes: 'excel',
  unmergeCells: 'excel',
  unprotectSheet: 'excel',
  updateChart: 'excel',
  updatePivotTable: 'excel',
  wrapText: 'excel',
  // ==================== Word commands ====================
  getActiveDocument: 'word',
  getDocumentText: 'word',
  insertText: 'word',
  findReplace: 'word',
  setFont: 'word',
  applyStyle: 'word',
  insertTable: 'word',
  generateTOC: 'word',
  addComment: 'word',
  getBookmarks: 'word',
  getComments: 'word',
  getDocumentStats: 'word',
  getOpenDocuments: 'word',
  insertBookmark: 'word',
  insertFooter: 'word',
  insertHeader: 'word',
  insertHyperlink: 'word',
  insertImage: 'word',
  insertPageBreak: 'word',
  openDocument: 'word',
  setPageSetup: 'word',
  setParagraph: 'word',
  switchDocument: 'word',
  // ==================== PPT commands ====================
  getActivePresentation: 'ppt',
  addSlide: 'ppt',
  unifyFont: 'ppt',
  beautifySlide: 'ppt',
  addAnimation: 'ppt',
  addAnimationPreset: 'ppt',
  addArrow: 'ppt',
  addConnector: 'ppt',
  addEmphasisAnimation: 'ppt',
  addMasterElement: 'ppt',
  addPageIndicator: 'ppt',
  addPptHyperlink: 'ppt',
  addShape: 'ppt',
  addTextBox: 'ppt',
  addTitleDecoration: 'ppt',
  alignShapes: 'ppt',
  applyColorScheme: 'ppt',
  applyTransitionToAll: 'ppt',
  autoBeautifySlide: 'ppt',
  autoLayout: 'ppt',
  beautifyAllSlides: 'ppt',
  closePresentation: 'ppt',
  create3DText: 'ppt',
  createDonutChart: 'ppt',
  createFlowChart: 'ppt',
  createGauge: 'ppt',
  createGrid: 'ppt',
  createKpiCards: 'ppt',
  createMiniCharts: 'ppt',
  createOrgChart: 'ppt',
  createPresentation: 'ppt',
  createProgressBar: 'ppt',
  createStyledTable: 'ppt',
  createTimeline: 'ppt',
  deletePptImage: 'ppt',
  deleteShape: 'ppt',
  deleteSlide: 'ppt',
  deleteTextBox: 'ppt',
  distributeShapes: 'ppt',
  duplicateShape: 'ppt',
  duplicateSlide: 'ppt',
  endSlideShow: 'ppt',
  findPptText: 'ppt',
  getAnimations: 'ppt',
  getOpenPresentations: 'ppt',
  getPptTableCell: 'ppt',
  getShapes: 'ppt',
  getSlideCount: 'ppt',
  getSlideInfo: 'ppt',
  getSlideMaster: 'ppt',
  getSlideNotes: 'ppt',
  getSlideTitle: 'ppt',
  getTextBoxes: 'ppt',
  groupShapes: 'ppt',
  insertPptChart: 'ppt',
  insertPptImage: 'ppt',
  insertPptTable: 'ppt',
  moveSlide: 'ppt',
  openPresentation: 'ppt',
  removeAnimation: 'ppt',
  removePptHyperlink: 'ppt',
  removeSlideTransition: 'ppt',
  replacePptText: 'ppt',
  set3DDepth: 'ppt',
  set3DMaterial: 'ppt',
  set3DRotation: 'ppt',
  setAnimationOrder: 'ppt',
  setBackgroundColor: 'ppt',
  setBackgroundGradient: 'ppt',
  setBackgroundImage: 'ppt',
  setImageStyle: 'ppt',
  setMasterBackground: 'ppt',
  setPptChartData: 'ppt',
  setPptChartStyle: 'ppt',
  setPptDateTime: 'ppt',
  setPptFooter: 'ppt',
  setPptTableCell: 'ppt',
  setPptTableCellStyle: 'ppt',
  setPptTableRowStyle: 'ppt',
  setPptTableStyle: 'ppt',
  setShapeBorder: 'ppt',
  setShapeFullStyle: 'ppt',
  setShapeGradient: 'ppt',
  setShapePosition: 'ppt',
  setShapeRoundness: 'ppt',
  setShapeShadow: 'ppt',
  setShapeStyle: 'ppt',
  setShapeText: 'ppt',
  setShapeTransparency: 'ppt',
  setShapeZOrder: 'ppt',
  setSlideBackground: 'ppt',
  setSlideContent: 'ppt',
  setSlideLayout: 'ppt',
  setSlideNotes: 'ppt',
  setSlideNumber: 'ppt',
  setSlideSubtitle: 'ppt',
  setSlideTitle: 'ppt',
  setSlideTransition: 'ppt',
  setTextBoxStyle: 'ppt',
  setTextBoxText: 'ppt',
  smartDistribute: 'ppt',
  startSlideShow: 'ppt',
  switchPresentation: 'ppt',
  switchSlide: 'ppt',
};

interface PendingCommand {
  action: string;
  params: Record<string, unknown>;
  requestId: string;
  resolve: (result: unknown) => void;
  reject: (error: Error) => void;
  timeout: NodeJS.Timeout;
}

/**
 * Mac polling server class
 * Handles polling requests from the WPS add-in, sends commands and receives results
 */
class MacPollServer {
  private server: http.Server | null = null;
  private pendingCommand: PendingCommand | null = null;
  private currentApp: string = '';
  private _isRunning: boolean = false;
  private port: number = 58891;
  /** Issue #17: time of the last poll request from the WPS add-in, used to tell whether it is connected */
  private lastPollTime: number = 0;

  get isRunning(): boolean {
    return this._isRunning;
  }

  /**
   * Start the polling server
   * The server handles three kinds of request:
   * 1. GET /poll - WPS add-in polls for commands
   * 2. POST /result - WPS add-in returns results
   * 3. OPTIONS - CORS preflight
   */
  async start(listenPort: number = 58891): Promise<void> {
    if (this._isRunning) {
      log.debug('[Mac] Poll server already running');
      return;
    }

    this.port = listenPort;

    return new Promise((resolve, reject) => {
      this.server = http.createServer((req, res) => {
        // CORS headers are required, otherwise requests from the WPS add-in are blocked
        res.setHeader('Access-Control-Allow-Origin', '*');
        res.setHeader('Access-Control-Allow-Methods', 'GET, POST, OPTIONS');
        res.setHeader('Access-Control-Allow-Headers', 'Content-Type');
        res.setHeader('Content-Type', 'application/json');

        // Handle the OPTIONS preflight sent before each POST
        if (req.method === 'OPTIONS') {
          res.writeHead(200);
          res.end();
          return;
        }

        const url = req.url || '';

        if (url === '/poll' && req.method === 'GET') {
          this.handlePoll(res);
        } else if (url === '/result' && req.method === 'POST') {
          this.handleResult(req, res);
        } else if (url === '/status') {
          // Status endpoint
          res.end(JSON.stringify({
            status: 'running',
            currentApp: this.currentApp,
            hasPendingCommand: !!this.pendingCommand
          }));
        } else {
          res.writeHead(404);
          res.end(JSON.stringify({ error: 'Not found' }));
        }
      });

      this.server.on('error', (err: NodeJS.ErrnoException) => {
        if (err.code === 'EADDRINUSE') {
          log.warn(`[Mac] Port ${this.port} already in use, trying to reuse`);
          // The port is in use, an earlier instance may still be running
          this._isRunning = true;
          resolve();
        } else {
          reject(err);
        }
      });

      this.server.listen(this.port, '127.0.0.1', () => {
        this._isRunning = true;
        log.info(`[Mac] Poll server started on port ${this.port}`);
        resolve();
      });
    });
  }

  /**
   * Handle a poll request
   * WPS add-in asks for work every 500ms
   */
  private handlePoll(res: http.ServerResponse): void {
    // Issue #17: record the poll time, used to tell whether the add-in is connected
    this.lastPollTime = Date.now();

    if (this.pendingCommand) {
      const cmd = {
        action: this.pendingCommand.action,
        params: this.pendingCommand.params,
        requestId: this.pendingCommand.requestId
      };
      log.debug('[Mac] Sending command to addon', { action: cmd.action, requestId: cmd.requestId });
      res.end(JSON.stringify({ command: cmd }));
    } else {
      // No work, return an empty reply
      res.end(JSON.stringify({}));
    }
  }

  /**
   * Handle a returned result
   * WPS add-in POSTs the result after running a command
   */
  private handleResult(req: http.IncomingMessage, res: http.ServerResponse): void {
    let body = '';

    req.on('data', (chunk) => {
      body += chunk.toString();
    });

    req.on('end', () => {
      try {
        const data = JSON.parse(body);
        log.debug('[Mac] Received result', { requestId: data.requestId, success: data.result?.success });

        if (this.pendingCommand && data.requestId === this.pendingCommand.requestId) {
          // Clear the timeout timer
          clearTimeout(this.pendingCommand.timeout);

          // Return the result
          this.pendingCommand.resolve(data.result);
          this.pendingCommand = null;
        } else {
          log.warn('[Mac] Received result for unknown request', { requestId: data.requestId });
        }

        res.end(JSON.stringify({ ok: true }));
      } catch (e) {
        log.error('[Mac] Failed to parse result', { error: e, body });
        res.writeHead(400);
        res.end(JSON.stringify({ error: 'Invalid JSON' }));
      }
    });
  }

  /**
   * Run a WPS command
   * The main public method. It:
   * 1. Checks whether to switch app
   * 2. Queues the command for the WPS add-in to fetch
   * 3. Waits for the result
   */
  async executeCommand(action: string, params: Record<string, unknown> = {}, timeout: number = 30000): Promise<unknown> {
    // Work out which app is needed
    const requiredApp = this.getRequiredApp(action);

    // If the app must be switched
    if (requiredApp && requiredApp !== this.currentApp) {
      // Issue #17: if the WPS add-in is already polling (a request in the last 5 seconds),
      // update currentApp directly without switchApp (so pkill does not kill a running WPS)
      const pollAge = Date.now() - this.lastPollTime;
      if (this.lastPollTime > 0 && pollAge < 5000) {
        log.info(`[Mac] WPS addon already connected (last poll ${pollAge}ms ago), updating currentApp to ${requiredApp}`);
        this.currentApp = requiredApp;
      } else {
        log.info(`[Mac] Switching app from ${this.currentApp || 'none'} to ${requiredApp}`);
        await this.switchApp(requiredApp);
      }
    }

    // Send the command and wait for the result
    return new Promise((resolve, reject) => {
      const requestId = `req-${Date.now()}-${Math.random().toString(36).substr(2, 9)}`;

      // Timeout handling
      const timeoutHandle = setTimeout(() => {
        if (this.pendingCommand?.requestId === requestId) {
          this.pendingCommand = null;
          reject(new Error(`Command timeout after ${timeout}ms: ${action}`));
        }
      }, timeout);

      this.pendingCommand = {
        action,
        params,
        requestId,
        resolve,
        reject,
        timeout: timeoutHandle
      };

      log.debug('[Mac] Command queued', { action, requestId });
    });
  }

  /**
   * Get the app type a command needs
   */
  private getRequiredApp(action: string): string {
    return COMMAND_APP_MAP[action] || '';
  }

  /**
   * Switch WPS app
   * Calls wps-auto.sh to close the current app and start the target one
   */
  private async switchApp(app: string): Promise<void> {
    // wps-auto.sh script path - in the wps-claude-assistant folder
    const scriptPath = path.join(__dirname, '../../../wps-claude-assistant/wps-auto.sh');

    return new Promise((resolve, _reject) => {
      log.info(`[Mac] Executing switch script: ${scriptPath} switch ${app}`);

      exec(`"${scriptPath}" switch ${app}`, { timeout: 60000 }, (error, stdout, stderr) => {
        if (error) {
          log.error('[Mac] Switch app failed', { error, stderr });
          // Do not reject when switching fails, let the command try anyway
          // The user may have opened the right app manually
          log.warn('[Mac] Continuing despite switch failure');
        } else {
          log.info(`[Mac] Switched to ${app}`, { stdout: stdout.trim() });
        }

        this.currentApp = app;

        // Give the WPS add-in time to connect
        setTimeout(() => resolve(), 2000);
      });
    });
  }

  /**
   * Stop the server
   */
  stop(): void {
    if (this.pendingCommand) {
      clearTimeout(this.pendingCommand.timeout);
      this.pendingCommand.reject(new Error('Server stopped'));
      this.pendingCommand = null;
    }

    if (this.server) {
      this.server.close();
      this.server = null;
      this._isRunning = false;
      log.info('[Mac] Poll server stopped');
    }
  }

  /**
   * Get the connected app type
   */
  getCurrentApp(): string {
    return this.currentApp;
  }

  /**
   * Set the current app (for external status updates)
   */
  setCurrentApp(app: string): void {
    this.currentApp = app;
  }
}

// Export a singleton - the whole app shares one server
export const macPollServer = new MacPollServer();

export default MacPollServer;
