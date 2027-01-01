/**
 * Input: workbook tool parameters
 * Output: workbook results
 * Pos: Excel workbook tools. If you change this file, update this header and the README in its folder.
 */

import { v4 as uuidv4 } from 'uuid';
import {
  ToolDefinition,
  ToolHandler,
  ToolCallResult,
  ToolCategory,
  RegisteredTool,
} from '../../types/tools';
import { wpsClient } from '../../client/wps-client';
import { WpsAppType } from '../../types/wps';

/**
 * Open an Excel workbook at a path
 */
export const openWorkbookDefinition: ToolDefinition = {
  name: 'wps_excel_open_workbook',
  description: 'Open an Excel workbook at a given path.',
  category: ToolCategory.SPREADSHEET,
  inputSchema: {
    type: 'object',
    properties: {
      filePath: {
        type: 'string',
        description: 'Workbook file path',
      },
    },
    required: ['filePath'],
  },
};

export const openWorkbookHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { filePath } = args as { filePath: string };
  if (!filePath) {
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: 'Provide the workbook file path' }],
      error: 'Missing file path',
    };
  }
  try {
    const params = { filePath, path: filePath };
    const response = await wpsClient.executeMethod<{ message: string }>(
      'openWorkbook',
      params,
      WpsAppType.SPREADSHEET
    );
    if (!response.success) {
      return { id: uuidv4(), success: false, content: [{ type: 'text', text: ` Failed to open the workbook: ${response.error}` }], error: response.error };
    }
    return { id: uuidv4(), success: true, content: [{ type: 'text', text: ` Workbook opened: ${filePath}` }] };
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return { id: uuidv4(), success: false, content: [{ type: 'text', text: ` Error opening the workbook: ${errMsg}` }], error: errMsg };
  }
};

/**
 * List all open workbooks
 */
export const getOpenWorkbooksDefinition: ToolDefinition = {
  name: 'wps_excel_get_open_workbooks',
  description: 'List all open Excel workbooks.',
  category: ToolCategory.SPREADSHEET,
  inputSchema: {
    type: 'object',
    properties: {},
    required: [],
  },
};

export const getOpenWorkbooksHandler: ToolHandler = async (
  _args: Record<string, unknown>
): Promise<ToolCallResult> => {
  try {
    const response = await wpsClient.executeMethod<{ workbooks: string[] }>(
      'getOpenWorkbooks',
      {},
      WpsAppType.SPREADSHEET
    );
    if (!response.success) {
      return { id: uuidv4(), success: false, content: [{ type: 'text', text: ` Failed to list the workbooks: ${response.error}` }], error: response.error };
    }
    const list = response.data?.workbooks || [];
    return { id: uuidv4(), success: true, content: [{ type: 'text', text: ` Open workbooks (${list.length}):\n${list.join('\n') || 'none'}` }] };
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return { id: uuidv4(), success: false, content: [{ type: 'text', text: ` Error listing the workbooks: ${errMsg}` }], error: errMsg };
  }
};

/**
 * Switch to a workbook by name
 */
export const switchWorkbookDefinition: ToolDefinition = {
  name: 'wps_excel_switch_workbook',
  description: 'Switch to an Excel workbook by name.',
  category: ToolCategory.SPREADSHEET,
  inputSchema: {
    type: 'object',
    properties: {
      name: {
        type: 'string',
        description: 'Workbook name',
      },
    },
    required: ['name'],
  },
};

export const switchWorkbookHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { name } = args as { name: string };
  if (!name) {
    return { id: uuidv4(), success: false, content: [{ type: 'text', text: 'Provide the workbook name' }], error: 'Missing workbook name' };
  }
  try {
    const response = await wpsClient.executeMethod<{ message: string }>(
      'switchWorkbook',
      { name },
      WpsAppType.SPREADSHEET
    );
    if (!response.success) {
      return { id: uuidv4(), success: false, content: [{ type: 'text', text: ` Failed to switch workbook: ${response.error}` }], error: response.error };
    }
    return { id: uuidv4(), success: true, content: [{ type: 'text', text: ` Switched to workbook: ${name}` }] };
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return { id: uuidv4(), success: false, content: [{ type: 'text', text: ` Error switching workbook: ${errMsg}` }], error: errMsg };
  }
};

/**
 * Close a workbook
 */
export const closeWorkbookDefinition: ToolDefinition = {
  name: 'wps_excel_close_workbook',
  description: 'Close an Excel workbook, optionally saving it.',
  category: ToolCategory.SPREADSHEET,
  inputSchema: {
    type: 'object',
    properties: {
      name: {
        type: 'string',
        description: 'Workbook name. Closes the current workbook if left out',
      },
      save: {
        type: 'boolean',
        description: 'Whether to save, default true',
      },
    },
    required: [],
  },
};

export const closeWorkbookHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { name, save } = args as { name?: string; save?: boolean };
  try {
    const response = await wpsClient.executeMethod<{ message: string }>(
      'closeWorkbook',
      { name, save: save !== false },
      WpsAppType.SPREADSHEET
    );
    if (!response.success) {
      return { id: uuidv4(), success: false, content: [{ type: 'text', text: ` Failed to close the workbook: ${response.error}` }], error: response.error };
    }
    return { id: uuidv4(), success: true, content: [{ type: 'text', text: ` Workbook closed${name ? ': ' + name : ''}${save !== false ? ' (saved)' : ' (not saved)'}` }] };
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return { id: uuidv4(), success: false, content: [{ type: 'text', text: ` Error closing the workbook: ${errMsg}` }], error: errMsg };
  }
};

/**
 * Create a blank workbook
 */
export const createWorkbookDefinition: ToolDefinition = {
  name: 'wps_excel_create_workbook',
  description: 'Create a blank Excel workbook.',
  category: ToolCategory.SPREADSHEET,
  inputSchema: {
    type: 'object',
    properties: {},
    required: [],
  },
};

export const createWorkbookHandler: ToolHandler = async (
  _args: Record<string, unknown>
): Promise<ToolCallResult> => {
  try {
    const response = await wpsClient.executeMethod<{ message: string }>(
      'createWorkbook',
      {},
      WpsAppType.SPREADSHEET
    );
    if (!response.success) {
      return { id: uuidv4(), success: false, content: [{ type: 'text', text: ` Failed to create the workbook: ${response.error}` }], error: response.error };
    }
    return { id: uuidv4(), success: true, content: [{ type: 'text', text: 'New workbook created' }] };
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return { id: uuidv4(), success: false, content: [{ type: 'text', text: ` Error creating the workbook: ${errMsg}` }], error: errMsg };
  }
};

/**
 * Get the value of a cell
 */
export const getCellValueDefinition: ToolDefinition = {
  name: 'wps_excel_get_cell_value',
  description: 'Get the value of an Excel cell.',
  category: ToolCategory.SPREADSHEET,
  inputSchema: {
    type: 'object',
    properties: {
      sheet: { type: 'string', description: 'Worksheet name' },
      row: { type: 'number', description: 'Row number (starting from 1)' },
      col: { type: 'number', description: 'Column number (starting from 1)' },
    },
    required: ['sheet', 'row', 'col'],
  },
};

export const getCellValueHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { sheet, row, col } = args as { sheet: string; row: number; col: number };
  try {
    const response = await wpsClient.executeMethod<{ value: unknown }>(
      'getCellValue',
      { sheet, row, col },
      WpsAppType.SPREADSHEET
    );
    if (!response.success) {
      return { id: uuidv4(), success: false, content: [{ type: 'text', text: ` Failed to get the cell value: ${response.error}` }], error: response.error };
    }
    return { id: uuidv4(), success: true, content: [{ type: 'text', text: ` Cell value: ${JSON.stringify(response.data?.value)}` }] };
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return { id: uuidv4(), success: false, content: [{ type: 'text', text: ` Error getting the cell value: ${errMsg}` }], error: errMsg };
  }
};

/**
 * Set the value of a cell
 */
export const setCellValueDefinition: ToolDefinition = {
  name: 'wps_excel_set_cell_value',
  description: 'Set the value of an Excel cell.',
  category: ToolCategory.SPREADSHEET,
  inputSchema: {
    type: 'object',
    properties: {
      sheet: { type: 'string', description: 'Worksheet name' },
      row: { type: 'number', description: 'Row number (starting from 1)' },
      col: { type: 'number', description: 'Column number (starting from 1)' },
      value: { type: 'string', description: 'Value to set' },
    },
    required: ['sheet', 'row', 'col', 'value'],
  },
};

export const setCellValueHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { sheet, row, col, value } = args as { sheet: string; row: number; col: number; value: string };
  try {
    const response = await wpsClient.executeMethod<{ message: string }>(
      'setCellValue',
      { sheet, row, col, value },
      WpsAppType.SPREADSHEET
    );
    if (!response.success) {
      return { id: uuidv4(), success: false, content: [{ type: 'text', text: ` Failed to set the cell value: ${response.error}` }], error: response.error };
    }
    return { id: uuidv4(), success: true, content: [{ type: 'text', text: ` Cell value set: ${sheet}!R${row}C${col} = ${value}` }] };
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return { id: uuidv4(), success: false, content: [{ type: 'text', text: ` Error setting the cell value: ${errMsg}` }], error: errMsg };
  }
};

/**
 * Get the formula of a cell
 */
export const getFormulaDefinition: ToolDefinition = {
  name: 'wps_excel_get_formula',
  description: 'Get the formula in an Excel cell.',
  category: ToolCategory.SPREADSHEET,
  inputSchema: {
    type: 'object',
    properties: {
      sheet: { type: 'string', description: 'Worksheet name' },
      cell: { type: 'string', description: 'Cell address, such as A1, B2' },
    },
    required: ['sheet', 'cell'],
  },
};

export const getFormulaHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { sheet, cell } = args as { sheet: string; cell: string };
  try {
    const response = await wpsClient.executeMethod<{ formula: string }>(
      'getFormula',
      { sheet, cell },
      WpsAppType.SPREADSHEET
    );
    if (!response.success) {
      return { id: uuidv4(), success: false, content: [{ type: 'text', text: ` Failed to get the formula: ${response.error}` }], error: response.error };
    }
    return { id: uuidv4(), success: true, content: [{ type: 'text', text: ` Formula in cell ${cell}: ${response.data?.formula || 'no formula'}` }] };
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return { id: uuidv4(), success: false, content: [{ type: 'text', text: ` Error getting the formula: ${errMsg}` }], error: errMsg };
  }
};

/**
 * Get cell details
 */
export const getCellInfoDefinition: ToolDefinition = {
  name: 'wps_excel_get_cell_info',
  description: 'Get cell details (value, formula, format and more).',
  category: ToolCategory.SPREADSHEET,
  inputSchema: {
    type: 'object',
    properties: {
      sheet: { type: 'string', description: 'Worksheet name' },
      cell: { type: 'string', description: 'Cell address, such as A1' },
    },
    required: ['sheet', 'cell'],
  },
};

export const getCellInfoHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { sheet, cell } = args as { sheet: string; cell: string };
  try {
    const response = await wpsClient.executeMethod<Record<string, unknown>>(
      'getCellInfo',
      { sheet, cell },
      WpsAppType.SPREADSHEET
    );
    if (!response.success) {
      return { id: uuidv4(), success: false, content: [{ type: 'text', text: ` Failed to get the cell details: ${response.error}` }], error: response.error };
    }
    return { id: uuidv4(), success: true, content: [{ type: 'text', text: ` Details of cell ${cell}:\n${JSON.stringify(response.data, null, 2)}` }] };
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return { id: uuidv4(), success: false, content: [{ type: 'text', text: ` Error getting the cell details: ${errMsg}` }], error: errMsg };
  }
};

/**
 * Clear a range
 */
export const clearRangeDefinition: ToolDefinition = {
  name: 'wps_excel_clear_range',
  description: 'Clear the contents, formats or everything in a range.',
  category: ToolCategory.SPREADSHEET,
  inputSchema: {
    type: 'object',
    properties: {
      range: { type: 'string', description: 'Range address, such as A1:C10' },
      sheet: { type: 'string', description: 'Worksheet name. Defaults to the current worksheet' },
      type: {
        type: 'string',
        description: 'What to clear: all, contents (contents only), formats (formats only)',
        enum: ['all', 'contents', 'formats'],
      },
    },
    required: ['range'],
  },
};

export const clearRangeHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { range, sheet, type } = args as { range: string; sheet?: string; type?: string };
  try {
    const response = await wpsClient.executeMethod<{ message: string }>(
      'clearRange',
      { range, sheet, type: type || 'all' },
      WpsAppType.SPREADSHEET
    );
    if (!response.success) {
      return { id: uuidv4(), success: false, content: [{ type: 'text', text: ` Failed to clear the range: ${response.error}` }], error: response.error };
    }
    const typeLabel = type === 'contents' ? 'contents' : type === 'formats' ? 'formats' : 'everything';
    return { id: uuidv4(), success: true, content: [{ type: 'text', text: ` Range ${range} cleared: ${typeLabel}` }] };
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return { id: uuidv4(), success: false, content: [{ type: 'text', text: ` Error clearing the range: ${errMsg}` }], error: errMsg };
  }
};

/**
 * Export all workbook Tools
 */
export const workbookTools: RegisteredTool[] = [
  { definition: openWorkbookDefinition, handler: openWorkbookHandler },
  { definition: getOpenWorkbooksDefinition, handler: getOpenWorkbooksHandler },
  { definition: switchWorkbookDefinition, handler: switchWorkbookHandler },
  { definition: closeWorkbookDefinition, handler: closeWorkbookHandler },
  { definition: createWorkbookDefinition, handler: createWorkbookHandler },
  { definition: getCellValueDefinition, handler: getCellValueHandler },
  { definition: setCellValueDefinition, handler: setCellValueHandler },
  { definition: getFormulaDefinition, handler: getFormulaHandler },
  { definition: getCellInfoDefinition, handler: getCellInfoHandler },
  { definition: clearRangeDefinition, handler: clearRangeHandler },
];

export default workbookTools;
