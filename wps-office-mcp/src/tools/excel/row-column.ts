/**
 * Input: row and column tool parameters
 * Output: row and column insert, delete, hide and group results
 * Pos: Excel row and column tools. If you change this file, update this header and the README in its folder.
 * Excel row and column tools
 * Inserts, deletes, hides, shows and groups rows and columns
 *
 * Contains:
 * - wps_excel_insert_rows: insert several rows
 * - wps_excel_insert_columns: insert several columns
 * - wps_excel_delete_rows: delete several rows
 * - wps_excel_delete_columns: delete several columns
 * - wps_excel_hide_rows: hide rows
 * - wps_excel_show_rows: show rows
 * - wps_excel_show_columns: show columns
 * - wps_excel_group_rows: group rows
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
 * insert several rows
 */
export const insertRowsDefinition: ToolDefinition = {
  name: 'wps_excel_insert_rows',
  description: 'Insert one or more rows at a position in Excel.',
  category: ToolCategory.SPREADSHEET,
  inputSchema: {
    type: 'object',
    properties: {
      row: { type: 'number', description: 'Insert before this row (starting from 1)' },
      count: { type: 'number', description: 'Number of rows to insert, default 1' },
      sheet: { type: 'string', description: 'Worksheet name. Defaults to the active worksheet' },
    },
    required: ['row'],
  },
};

export const insertRowsHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { row, count, sheet } = args as { row: number; count?: number; sheet?: string };
  const insertCount = count || 1;
  try {
    const response = await wpsClient.executeMethod<{ message: string }>(
      'insertRows',
      { row, count: insertCount, sheet },
      WpsAppType.SPREADSHEET
    );
    if (!response.success) {
      return { id: uuidv4(), success: false, content: [{ type: 'text', text: ` Failed to insert rows: ${response.error}` }], error: response.error };
    }
    return { id: uuidv4(), success: true, content: [{ type: 'text', text: ` Inserted ${insertCount} rows before row ${row}` }] };
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return { id: uuidv4(), success: false, content: [{ type: 'text', text: ` Error inserting rows: ${errMsg}` }], error: errMsg };
  }
};

/**
 * insert several columns
 */
export const insertColumnsDefinition: ToolDefinition = {
  name: 'wps_excel_insert_columns',
  description: 'Insert one or more columns at a position in Excel.',
  category: ToolCategory.SPREADSHEET,
  inputSchema: {
    type: 'object',
    properties: {
      column: { type: 'string', description: 'Insert before this column, such as A, B, C' },
      count: { type: 'number', description: 'Number of columns to insert, default 1' },
      sheet: { type: 'string', description: 'Worksheet name. Defaults to the active worksheet' },
    },
    required: ['column'],
  },
};

export const insertColumnsHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { column, count, sheet } = args as { column: string; count?: number; sheet?: string };
  const insertCount = count || 1;
  try {
    const response = await wpsClient.executeMethod<{ message: string }>(
      'insertColumns',
      { column, count: insertCount, sheet },
      WpsAppType.SPREADSHEET
    );
    if (!response.success) {
      return { id: uuidv4(), success: false, content: [{ type: 'text', text: ` Failed to insert columns: ${response.error}` }], error: response.error };
    }
    return { id: uuidv4(), success: true, content: [{ type: 'text', text: ` Inserted ${insertCount} columns before column ${column}` }] };
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return { id: uuidv4(), success: false, content: [{ type: 'text', text: ` Error inserting columns: ${errMsg}` }], error: errMsg };
  }
};

/**
 * delete several rows
 */
export const deleteRowsDefinition: ToolDefinition = {
  name: 'wps_excel_delete_rows',
  description: 'Delete one or more rows at a position in Excel.',
  category: ToolCategory.SPREADSHEET,
  inputSchema: {
    type: 'object',
    properties: {
      startRow: { type: 'number', description: 'Start row number (starting from 1)' },
      count: { type: 'number', description: 'Number of rows to delete, default 1' },
      sheet: { type: 'string', description: 'Worksheet name. Defaults to the active worksheet' },
    },
    required: ['startRow'],
  },
};

export const deleteRowsHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { startRow, count, sheet } = args as { startRow: number; count?: number; sheet?: string };
  const deleteCount = count || 1;
  try {
    const response = await wpsClient.executeMethod<{ message: string }>(
      'deleteRows',
      { startRow, count: deleteCount, sheet },
      WpsAppType.SPREADSHEET
    );
    if (!response.success) {
      return { id: uuidv4(), success: false, content: [{ type: 'text', text: ` Failed to delete rows: ${response.error}` }], error: response.error };
    }
    return { id: uuidv4(), success: true, content: [{ type: 'text', text: ` Deleted ${deleteCount} rows starting at row ${startRow}` }] };
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return { id: uuidv4(), success: false, content: [{ type: 'text', text: ` Error deleting rows: ${errMsg}` }], error: errMsg };
  }
};

/**
 * delete several columns
 */
export const deleteColumnsDefinition: ToolDefinition = {
  name: 'wps_excel_delete_columns',
  description: 'Delete one or more columns at a position in Excel.',
  category: ToolCategory.SPREADSHEET,
  inputSchema: {
    type: 'object',
    properties: {
      column: { type: 'string', description: 'Start column letter, such as A, B, C' },
      count: { type: 'number', description: 'Number of columns to delete, default 1' },
      sheet: { type: 'string', description: 'Worksheet name. Defaults to the active worksheet' },
    },
    required: ['column'],
  },
};

export const deleteColumnsHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { column, count, sheet } = args as { column: string; count?: number; sheet?: string };
  const deleteCount = count || 1;
  try {
    const response = await wpsClient.executeMethod<{ message: string }>(
      'deleteColumns',
      { column, count: deleteCount, sheet },
      WpsAppType.SPREADSHEET
    );
    if (!response.success) {
      return { id: uuidv4(), success: false, content: [{ type: 'text', text: ` Failed to delete columns: ${response.error}` }], error: response.error };
    }
    return { id: uuidv4(), success: true, content: [{ type: 'text', text: ` Deleted ${deleteCount} columns starting at column ${column}` }] };
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return { id: uuidv4(), success: false, content: [{ type: 'text', text: ` Error deleting columns: ${errMsg}` }], error: errMsg };
  }
};

/**
 * hide rows
 */
export const hideRowsDefinition: ToolDefinition = {
  name: 'wps_excel_hide_rows',
  description: 'Hide the rows in an Excel range.',
  category: ToolCategory.SPREADSHEET,
  inputSchema: {
    type: 'object',
    properties: {
      startRow: { type: 'number', description: 'Start row number (starting from 1)' },
      endRow: { type: 'number', description: 'End row number (starting from 1)' },
      sheet: { type: 'string', description: 'Worksheet name. Defaults to the active worksheet' },
    },
    required: ['startRow', 'endRow'],
  },
};

export const hideRowsHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { startRow, endRow, sheet } = args as { startRow: number; endRow: number; sheet?: string };
  try {
    const response = await wpsClient.executeMethod<{ message: string }>(
      'hideRows',
      { startRow, endRow, sheet },
      WpsAppType.SPREADSHEET
    );
    if (!response.success) {
      return { id: uuidv4(), success: false, content: [{ type: 'text', text: ` Failed to hide rows: ${response.error}` }], error: response.error };
    }
    return { id: uuidv4(), success: true, content: [{ type: 'text', text: ` Rows ${startRow} to ${endRow} hidden ` }] };
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return { id: uuidv4(), success: false, content: [{ type: 'text', text: ` Error hiding rows: ${errMsg}` }], error: errMsg };
  }
};

/**
 * show rows
 */
export const showRowsDefinition: ToolDefinition = {
  name: 'wps_excel_show_rows',
  description: 'Show hidden rows in Excel.',
  category: ToolCategory.SPREADSHEET,
  inputSchema: {
    type: 'object',
    properties: {
      startRow: { type: 'number', description: 'Start row number (starting from 1)' },
      endRow: { type: 'number', description: 'End row number (starting from 1)' },
      sheet: { type: 'string', description: 'Worksheet name. Defaults to the active worksheet' },
    },
    required: ['startRow', 'endRow'],
  },
};

export const showRowsHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { startRow, endRow, sheet } = args as { startRow: number; endRow: number; sheet?: string };
  try {
    const response = await wpsClient.executeMethod<{ message: string }>(
      'showRows',
      { startRow, endRow, sheet },
      WpsAppType.SPREADSHEET
    );
    if (!response.success) {
      return { id: uuidv4(), success: false, content: [{ type: 'text', text: ` Failed to show rows: ${response.error}` }], error: response.error };
    }
    return { id: uuidv4(), success: true, content: [{ type: 'text', text: ` Rows ${startRow} to ${endRow} shown ` }] };
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return { id: uuidv4(), success: false, content: [{ type: 'text', text: ` Error showing rows: ${errMsg}` }], error: errMsg };
  }
};

/**
 * show columns
 */
export const showColumnsDefinition: ToolDefinition = {
  name: 'wps_excel_show_columns',
  description: 'Show hidden columns in Excel.',
  category: ToolCategory.SPREADSHEET,
  inputSchema: {
    type: 'object',
    properties: {
      startColumn: { type: 'string', description: 'Start column letter, such as A' },
      endColumn: { type: 'string', description: 'End column letter, such as D' },
      sheet: { type: 'string', description: 'Worksheet name. Defaults to the active worksheet' },
    },
    required: ['startColumn', 'endColumn'],
  },
};

export const showColumnsHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { startColumn, endColumn, sheet } = args as { startColumn: string; endColumn: string; sheet?: string };
  try {
    const response = await wpsClient.executeMethod<{ message: string }>(
      'showColumns',
      { startColumn, endColumn, sheet },
      WpsAppType.SPREADSHEET
    );
    if (!response.success) {
      return { id: uuidv4(), success: false, content: [{ type: 'text', text: ` Failed to show columns: ${response.error}` }], error: response.error };
    }
    return { id: uuidv4(), success: true, content: [{ type: 'text', text: ` Columns ${startColumn} to ${endColumn} shown ` }] };
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return { id: uuidv4(), success: false, content: [{ type: 'text', text: ` Error showing columns: ${errMsg}` }], error: errMsg };
  }
};

/**
 * group rows
 */
export const groupRowsDefinition: ToolDefinition = {
  name: 'wps_excel_group_rows',
  description: 'Group rows in Excel so they can be collapsed and expanded.',
  category: ToolCategory.SPREADSHEET,
  inputSchema: {
    type: 'object',
    properties: {
      startRow: { type: 'number', description: 'Start row number (starting from 1)' },
      endRow: { type: 'number', description: 'End row number (starting from 1)' },
      sheet: { type: 'string', description: 'Worksheet name. Defaults to the active worksheet' },
    },
    required: ['startRow', 'endRow'],
  },
};

export const groupRowsHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { startRow, endRow, sheet } = args as { startRow: number; endRow: number; sheet?: string };
  try {
    const response = await wpsClient.executeMethod<{ message: string }>(
      'groupRows',
      { startRow, endRow, sheet },
      WpsAppType.SPREADSHEET
    );
    if (!response.success) {
      return { id: uuidv4(), success: false, content: [{ type: 'text', text: ` Failed to group rows: ${response.error}` }], error: response.error };
    }
    return { id: uuidv4(), success: true, content: [{ type: 'text', text: ` Rows ${startRow} to ${endRow} grouped ` }] };
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return { id: uuidv4(), success: false, content: [{ type: 'text', text: ` Error grouping rows: ${errMsg}` }], error: errMsg };
  }
};

/**
 * Export all row and column Tools
 */
export const rowColumnTools: RegisteredTool[] = [
  { definition: insertRowsDefinition, handler: insertRowsHandler },
  { definition: insertColumnsDefinition, handler: insertColumnsHandler },
  { definition: deleteRowsDefinition, handler: deleteRowsHandler },
  { definition: deleteColumnsDefinition, handler: deleteColumnsHandler },
  { definition: hideRowsDefinition, handler: hideRowsHandler },
  { definition: showRowsDefinition, handler: showRowsHandler },
  { definition: showColumnsDefinition, handler: showColumnsHandler },
  { definition: groupRowsDefinition, handler: groupRowsHandler },
];

export default rowColumnTools;
