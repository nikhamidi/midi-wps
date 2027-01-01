/**
 * Input: platform information and WPS call parameters
 * Output: WPS API call result
 * Pos: cross-platform WPS client. If you change this file, update this header and the README in its folder.
 * WPS communication client - cross-platform
 * Windows: calls the WPS COM interface through PowerShell
 * Mac: uses a reverse polling server (the MCP Server is the server and the WPS add-in polls it)
 *
 * This is needed for Mac support
 * WPS Mac add-in cannot start an HTTP server in the sandbox, so the roles are reversed
 */

import { spawn } from 'child_process';
import * as path from 'path';
import * as os from 'os';
import {
  WpsEndpointConfig,
  WpsApiRequest,
  WpsApiResponse,
  WpsAppType,
  WpsClientStatus,
  DocumentInfo,
  WorkbookInfo,
  PresentationInfo,
} from '../types/wps';
import { log, logRequest, logResponse } from '../utils/logger';
import { errorUtils } from '../utils/error';
import { macPollServer } from './mac-poll-server';

// Platform check
const PLATFORM = os.platform();
const IS_MAC = PLATFORM === 'darwin';
const IS_LINUX = PLATFORM === 'linux';
// Mac and Linux both use reverse polling (the wps-claude-assistant add-in over HTTP), only Windows uses PowerShell COM
const USE_POLL = IS_MAC || IS_LINUX;

// PowerShell script path (Windows)
const PS_SCRIPT_PATH = path.join(__dirname, '../../scripts/wps-com.ps1');

// Mac polling server port (can be set with the WPS_MCP_PORT environment variable)
const MAC_POLL_PORT = parseInt(process.env.WPS_MCP_PORT || '58891', 10);

/**
 * Make a call through the Mac polling server
 * Sends a command through the polling server and waits for the WPS add-in to fetch it and return the result
 */
async function execMacPoll(action: string, params: Record<string, unknown> = {}): Promise<unknown> {
  log.debug('Executing Mac Poll', { action, params });

  try {
    // Make sure the polling server is running
    if (!macPollServer.isRunning) {
      log.info('[Mac] Starting poll server...');
      await macPollServer.start(MAC_POLL_PORT);
    }

    // Run the command through the polling server
    const result = await macPollServer.executeCommand(action, params);
    return result;
  } catch (error) {
    log.error('Mac Poll call failed', { action, error });
    throw error;
  }
}

// PowerShell default timeout (milliseconds)
const PS_TIMEOUT = 30000;

// ==================== PPT target presentation lock (so the active presentation cannot drift when several are open)====================
// Once set with wps_ppt_set_active_target, every PRESENTATION call (executeMethod with WpsAppType.PRESENTATION)
// gets presentationName added automatically, and Get-TargetPres in wps-com.ps1 finds that exact presentation. A presentationName passed in a single call takes priority.
let pptTargetName: string | undefined;
export function setPptTarget(name?: string): void {
  pptTargetName = name && name.trim() ? name.trim() : undefined;
}
export function getPptTarget(): string | undefined {
  return pptTargetName;
}

/**
 * Run a PowerShell command (Windows)
 */
async function execPowerShell(action: string, params: Record<string, unknown> = {}): Promise<unknown> {
  return new Promise((resolve, reject) => {
    // JSON arguments go through the spawn args array, Node handles the Windows quoting
    const paramsJson = JSON.stringify(params);
    const args = [
      '-ExecutionPolicy', 'Bypass',
      '-File', PS_SCRIPT_PATH,
      '-Action', action,
      '-Params', paramsJson
    ];

    log.debug('Executing PowerShell', { action, params });

    const ps = spawn('powershell', args, {
      windowsHide: true,
      stdio: ['pipe', 'pipe', 'pipe']
    });

    let stdout = '';
    let stderr = '';
    let killed = false;

    // Timeout protection: if the PowerShell process hangs, send SIGTERM and log the PID
    const timeoutHandle = setTimeout(() => {
      killed = true;
      log.warn('PowerShell timeout, killing process', { pid: ps.pid, action, timeoutMs: PS_TIMEOUT });
      ps.kill('SIGTERM');
      reject(new Error(`PowerShell timed out (${PS_TIMEOUT}ms): ${action} (PID: ${ps.pid})`));
    }, PS_TIMEOUT);

    ps.stdout.on('data', (data) => {
      stdout += data.toString();
    });

    ps.stderr.on('data', (data) => {
      stderr += data.toString();
    });

    ps.on('close', (code) => {
      clearTimeout(timeoutHandle);
      if (killed) return; // timeout already handled, ignore later events

      if (code !== 0) {
        // Non-zero exit code: handle stderr with and without content separately, so an empty stderr does not reach JSON.parse
        if (stderr) {
          log.error('PowerShell error', { stderr, code, pid: ps.pid, action });
          reject(new Error(stderr));
        } else {
          log.error('PowerShell exited with non-zero code', { code, stdout: stdout.substring(0, 200), pid: ps.pid, action });
          reject(new Error(`PowerShell exit code ${code}: ${stdout.substring(0, 200) || '(no output)'}`));
        }
        return;
      }

      try {
        const result = JSON.parse(stdout.trim());
        resolve(result);
      } catch (_e) {
        log.error('Failed to parse PowerShell output', { stdout: stdout.substring(0, 200), pid: ps.pid, action });
        reject(new Error(`PowerShell output could not be parsed (not valid JSON): ${stdout.substring(0, 200)}`));
      }
    });

    ps.on('error', (err) => {
      clearTimeout(timeoutHandle);
      if (killed) return;
      log.error('PowerShell spawn error', { error: err.message, pid: ps.pid, action });
      reject(new Error(` Could not start the PowerShell process: ${err.message}`));
    });
  });
}

/**
 * Single entry point - chooses the call method by platform
 * Mac: reverse polling (the MCP Server is the server and the WPS add-in fetches commands)
 * Windows: PowerShell calls the COM interface
 */
async function execWpsAction(action: string, params: Record<string, unknown> = {}): Promise<unknown> {
  if (USE_POLL) {
    return execMacPoll(action, params);
  } else {
    return execPowerShell(action, params);
  }
}

/**
 * WPS client class - cross-platform communication
 * Windows: PowerShell COM bridge
 * Mac: HTTP calls the WPS add-in
 */
export class WpsClient {
  private status: WpsClientStatus;

  constructor(_config?: Partial<WpsEndpointConfig>) {
    this.status = { connected: false };
    const method = USE_POLL ? `HTTP Poll (${PLATFORM})` : 'PowerShell COM';
    log.info('WPS Client initialized', { method, platform: PLATFORM });
  }

  /**
   * Call the WPS interface (cross-platform)
   */
  async invokeAction<T = unknown>(action: string, params: Record<string, unknown> = {}): Promise<WpsApiResponse<T>> {
    const startTime = Date.now();
    logRequest(action, params);

    try {
      const result = await execWpsAction(action, params) as WpsApiResponse<T>;
      const duration = Date.now() - startTime;
      logResponse(action, result.success, duration);

      if (result.success) {
        this.status.connected = true;
        this.status.lastHeartbeat = new Date();
      }

      return result;
    } catch (error) {
      const duration = Date.now() - startTime;
      logResponse(action, false, duration);
      this.status.connected = false;
      throw errorUtils.wrap(error, `WPS call failed (${IS_MAC ? 'macOS polling' : 'PowerShell COM'}): ${action}`);
    }
  }

  /**
   * Compatible with the old API
   */
  async callApi<T = unknown>(request: WpsApiRequest): Promise<WpsApiResponse<T>> {
    const actionMap: Record<string, string> = {
      // Excel old API
      'workbook.getActive': 'getActiveWorkbook',
      'cell.getValue': 'getCellValue',
      'cell.setValue': 'setCellValue',
      'range.getData': 'getRangeData',
      'range.setData': 'setRangeData',
      // Word old API
      'document.getActive': 'getActiveDocument',
      'document.getText': 'getDocumentText',
      'document.insertText': 'insertText',
      // PPT old API
      'presentation.getActive': 'getActivePresentation',
      'presentation.addSlide': 'addSlide',
      // Old general API
      'file.save': 'save',
      'file.saveAs': 'saveAs',
      'file.open': 'openFile',
      'ping': 'ping',
    };
    const action = actionMap[request.method] || request.method;
    return this.invokeAction<T>(action, request.params || {});
  }

  /**
   * Check the WPS connection
   */
  async checkConnection(): Promise<boolean> {
    try {
      const result = await this.invokeAction('ping');
      this.status.connected = result.success;
      return result.success;
    } catch {
      this.status.connected = false;
      this.status.error = 'Connection check failed';
      return false;
    }
  }

  /**
   * Get the client state
   */
  getStatus(): WpsClientStatus {
    return { ...this.status };
  }

  // ==================== Spreadsheet operations (WPS Spreadsheets) ====================

  async getActiveWorkbook(): Promise<WorkbookInfo | null> {
    const response = await this.invokeAction<WorkbookInfo>('getActiveWorkbook');
    return response.success ? response.data || null : null;
  }

  async getCellValue(sheet: string | number, row: number, col: number): Promise<unknown> {
    const response = await this.invokeAction<{ value: unknown }>('getCellValue', { sheet, row, col });
    return response.data?.value;
  }

  async setCellValue(sheet: string | number, row: number, col: number, value: unknown): Promise<boolean> {
    const response = await this.invokeAction('setCellValue', { sheet, row, col, value });
    return response.success;
  }

  async getRangeData(sheet: string | number, range: string): Promise<unknown[][]> {
    const response = await this.invokeAction<{ data: unknown[][] }>('getRangeData', { sheet, range });
    return response.data?.data || [];
  }

  async setRangeData(sheet: string | number, range: string, data: unknown[][]): Promise<boolean> {
    const response = await this.invokeAction('setRangeData', { sheet, range, data });
    return response.success;
  }

  async setFormula(sheet: string | number, row: number, col: number, formula: string): Promise<boolean> {
    const response = await this.invokeAction('setFormula', { sheet, row, col, formula });
    return response.success;
  }

  // ==================== Document operations (WPS Writer) ====================

  async getActiveDocument(): Promise<DocumentInfo | null> {
    const response = await this.invokeAction<DocumentInfo>('getActiveDocument');
    return response.success ? response.data || null : null;
  }

  async createDocument(): Promise<boolean> {
    const response = await this.invokeAction('createDocument');
    return response.success;
  }

  async insertText(text: string, position?: number): Promise<boolean> {
    const response = await this.invokeAction('insertText', { text, position });
    return response.success;
  }

  async getDocumentText(): Promise<string> {
    const response = await this.invokeAction<{ text: string }>('getDocumentText');
    return response.data?.text || '';
  }

  // ==================== Presentation operations (WPS Presentation) ====================

  async getActivePresentation(): Promise<PresentationInfo | null> {
    const response = await this.invokeAction<PresentationInfo>('getActivePresentation');
    return response.success ? response.data || null : null;
  }

  async createPresentation(): Promise<boolean> {
    const response = await this.invokeAction('createPresentation');
    return response.success;
  }

  async addSlide(layout?: string): Promise<boolean> {
    const response = await this.invokeAction('addSlide', { layout });
    return response.success;
  }

  // ==================== General operations ====================

  async executeMethod<T = unknown>(
    method: string,
    params?: Record<string, unknown>,
    appType?: WpsAppType
  ): Promise<WpsApiResponse<T>> {
    let finalParams: Record<string, unknown> = params || {};
    // With a locked target, add presentationName to presentation calls automatically (unless already given)
    if (appType === WpsAppType.PRESENTATION && pptTargetName && finalParams.presentationName === undefined) {
      finalParams = { ...finalParams, presentationName: pptTargetName };
    }
    return this.invokeAction<T>(method, finalParams);
  }

  async openFile(filePath: string, _appType?: WpsAppType): Promise<boolean> {
    const response = await this.invokeAction('openFile', { path: filePath });
    return response.success;
  }

  async saveFile(_appType?: WpsAppType): Promise<boolean> {
    const response = await this.invokeAction('save');
    return response.success;
  }

  async saveFileAs(filePath: string, _appType?: WpsAppType): Promise<boolean> {
    const response = await this.invokeAction('saveAs', { path: filePath });
    return response.success;
  }
}

// Export a singleton
export const wpsClient = new WpsClient();

export default WpsClient;
