/**
 * Input: comment, protection, formula, image and hyperlink tool parameters
 * Output: results for comments, unprotecting, locking cells, array formulas, images and hyperlinks
 * Pos: Excel comment, protection and extension tools. If you change this file, update this header and the README in its folder.
 * Excel comment and protection tools, with extensions
 * Handles comments, worksheet unprotecting, cell locking, array formulas, images, hyperlinks and more
 *
 * Contains:
 * - wps_excel_delete_cell_comment: Delete a cell comment
 * - wps_excel_get_cell_comments: get cell comments
 * - wps_excel_unprotect_sheet: Unprotect the worksheet
 * - wps_excel_lock_cells: lock or unlock cells
 * - wps_excel_set_array_formula: Set an array formula
 * - wps_excel_insert_excel_image: Insert an image
 * - wps_excel_set_hyperlink: Set a hyperlink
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
 * Delete a cell comment
 */
export const deleteCellCommentDefinition: ToolDefinition = {
  name: 'wps_excel_delete_cell_comment',
  description: 'Delete the comment on an Excel cell.',
  category: ToolCategory.SPREADSHEET,
  inputSchema: {
    type: 'object',
    properties: {
      cell: { type: 'string', description: 'Cell address, such as A1, B2' },
      sheet: { type: 'string', description: 'Worksheet name. Defaults to the active worksheet' },
    },
    required: ['cell'],
  },
};

export const deleteCellCommentHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { cell, sheet } = args as { cell: string; sheet?: string };
  try {
    const response = await wpsClient.executeMethod<{ message: string }>(
      'deleteCellComment',
      { cell, sheet },
      WpsAppType.SPREADSHEET
    );
    if (!response.success) {
      return { id: uuidv4(), success: false, content: [{ type: 'text', text: ` Failed to delete the comment: ${response.error}` }], error: response.error };
    }
    return { id: uuidv4(), success: true, content: [{ type: 'text', text: ` Comment deleted! Cell: ${cell}` }] };
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return { id: uuidv4(), success: false, content: [{ type: 'text', text: ` Error deleting the comment: ${errMsg}` }], error: errMsg };
  }
};

/**
 * get cell comments
 */
export const getCellCommentsDefinition: ToolDefinition = {
  name: 'wps_excel_get_cell_comments',
  description: 'Get all comments in an Excel range. Without a range, gets all comments on the current worksheet.',
  category: ToolCategory.SPREADSHEET,
  inputSchema: {
    type: 'object',
    properties: {
      range: { type: 'string', description: 'Range to check, such as A1:D10. Leave out to get all comments' },
      sheet: { type: 'string', description: 'Worksheet name. Defaults to the active worksheet' },
    },
    required: [],
  },
};

export const getCellCommentsHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { range, sheet } = args as { range?: string; sheet?: string };
  try {
    const response = await wpsClient.executeMethod<{
      comments: Array<{ cell: string; comment: string; author?: string }>;
    }>(
      'getCellComments',
      { range, sheet },
      WpsAppType.SPREADSHEET
    );
    if (!response.success || !response.data) {
      return { id: uuidv4(), success: false, content: [{ type: 'text', text: ` Failed to get comments: ${response.error}` }], error: response.error };
    }
    const comments = response.data.comments;
    if (!comments || comments.length === 0) {
      return { id: uuidv4(), success: true, content: [{ type: 'text', text: `${range ? ` Range ${range}` : 'The current worksheet'} has no comments ` }] };
    }
    let output = ` Found ${comments.length} comments:\n\n`;
    comments.forEach((c) => {
      output += `- ${c.cell}: ${c.comment}${c.author ? ` (author: ${c.author})` : ''}\n`;
    });
    return { id: uuidv4(), success: true, content: [{ type: 'text', text: output }] };
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return { id: uuidv4(), success: false, content: [{ type: 'text', text: ` Error getting comments: ${errMsg}` }], error: errMsg };
  }
};

/**
 * Unprotect the worksheet
 */
export const unprotectSheetDefinition: ToolDefinition = {
  name: 'wps_excel_unprotect_sheet',
  description: 'Unprotect the current worksheet.',
  category: ToolCategory.SPREADSHEET,
  inputSchema: {
    type: 'object',
    properties: {
      password: { type: 'string', description: 'Protection password (required if one was set)' },
    },
    required: [],
  },
};

export const unprotectSheetHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { password } = args as { password?: string };
  try {
    const response = await wpsClient.executeMethod<{ message: string }>(
      'unprotectSheet',
      { password },
      WpsAppType.SPREADSHEET
    );
    if (!response.success) {
      return { id: uuidv4(), success: false, content: [{ type: 'text', text: ` Failed to unprotect the worksheet: ${response.error}` }], error: response.error };
    }
    return { id: uuidv4(), success: true, content: [{ type: 'text', text: 'Worksheet unprotected!' }] };
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return { id: uuidv4(), success: false, content: [{ type: 'text', text: ` Error unprotecting the worksheet: ${errMsg}` }], error: errMsg };
  }
};

/**
 * lock or unlock cells
 */
export const lockCellsDefinition: ToolDefinition = {
  name: 'wps_excel_lock_cells',
  description: 'Lock or unlock cells in an Excel range (needs worksheet protection to take effect).',
  category: ToolCategory.SPREADSHEET,
  inputSchema: {
    type: 'object',
    properties: {
      range: { type: 'string', description: 'Range to lock or unlock, such as A1:D10' },
      locked: { type: 'boolean', description: 'true to lock, false to unlock' },
      sheet: { type: 'string', description: 'Worksheet name. Defaults to the active worksheet' },
    },
    required: ['range', 'locked'],
  },
};

export const lockCellsHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { range, locked, sheet } = args as { range: string; locked: boolean; sheet?: string };
  try {
    const response = await wpsClient.executeMethod<{ message: string }>(
      'lockCells',
      { range, locked, sheet },
      WpsAppType.SPREADSHEET
    );
    if (!response.success) {
      return { id: uuidv4(), success: false, content: [{ type: 'text', text: `${locked ? 'Lock' : 'Unlock'} cells failed: ${response.error}` }], error: response.error };
    }
    return { id: uuidv4(), success: true, content: [{ type: 'text', text: ` Cells ${locked ? 'locked' : 'unlocked'}! Range: ${range}` }] };
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return { id: uuidv4(), success: false, content: [{ type: 'text', text: `${locked ? 'Lock' : 'Unlock'} cells error: ${errMsg}` }], error: errMsg };
  }
};

/**
 * Set an array formula
 */
export const setArrayFormulaDefinition: ToolDefinition = {
  name: 'wps_excel_set_array_formula',
  description: 'Set an array formula (CSE) on an Excel range.',
  category: ToolCategory.SPREADSHEET,
  inputSchema: {
    type: 'object',
    properties: {
      range: { type: 'string', description: 'Range for the array formula, such as A1:A10' },
      formula: { type: 'string', description: 'Array formula, such as =A1:A10*B1:B10' },
      sheet: { type: 'string', description: 'Worksheet name. Defaults to the active worksheet' },
    },
    required: ['range', 'formula'],
  },
};

export const setArrayFormulaHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { range, formula, sheet } = args as { range: string; formula: string; sheet?: string };
  try {
    const response = await wpsClient.executeMethod<{ message: string }>(
      'setArrayFormula',
      { range, formula, sheet },
      WpsAppType.SPREADSHEET
    );
    if (!response.success) {
      return { id: uuidv4(), success: false, content: [{ type: 'text', text: ` Failed to set the array formula: ${response.error}` }], error: response.error };
    }
    return { id: uuidv4(), success: true, content: [{ type: 'text', text: ` Array formula set! Range: ${range}, formula: ${formula}` }] };
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return { id: uuidv4(), success: false, content: [{ type: 'text', text: ` Error setting the array formula: ${errMsg}` }], error: errMsg };
  }
};

/**
 * Insert an image in Excel
 */
export const insertExcelImageDefinition: ToolDefinition = {
  name: 'wps_excel_insert_excel_image',
  description: 'Insert an image in Excel at a position.',
  category: ToolCategory.SPREADSHEET,
  inputSchema: {
    type: 'object',
    properties: {
      filePath: { type: 'string', description: 'Image file path' },
      cell: { type: 'string', description: 'Cell address to insert at, such as A1. Defaults to the current selection' },
      width: { type: 'number', description: 'Image width (pixels). Defaults to the original width' },
      height: { type: 'number', description: 'Image height (pixels). Defaults to the original height' },
      sheet: { type: 'string', description: 'Worksheet name. Defaults to the active worksheet' },
    },
    required: ['filePath'],
  },
};

export const insertExcelImageHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { filePath, cell, width, height, sheet } = args as {
    filePath: string;
    cell?: string;
    width?: number;
    height?: number;
    sheet?: string;
  };
  try {
    // Cross-platform parameters: both macOS and Windows read params.path, so send path and imagePath
    const response = await wpsClient.executeMethod<{ message: string }>(
      'insertExcelImage',
      { filePath, path: filePath, imagePath: filePath, cell, width, height, sheet },
      WpsAppType.SPREADSHEET
    );
    if (!response.success) {
      return { id: uuidv4(), success: false, content: [{ type: 'text', text: ` Failed to insert the image: ${response.error}` }], error: response.error };
    }
    let text = ` Image inserted! File: ${filePath}`;
    if (cell) text += `, position: ${cell}`;
    if (width || height) text += `, size: ${width || 'auto'}x${height || 'auto'}`;
    return { id: uuidv4(), success: true, content: [{ type: 'text', text }] };
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return { id: uuidv4(), success: false, content: [{ type: 'text', text: ` Error inserting the image: ${errMsg}` }], error: errMsg };
  }
};

/**
 * Set a hyperlink
 */
export const setHyperlinkDefinition: ToolDefinition = {
  name: 'wps_excel_set_hyperlink',
  description: 'Set a hyperlink on an Excel cell.',
  category: ToolCategory.SPREADSHEET,
  inputSchema: {
    type: 'object',
    properties: {
      cell: { type: 'string', description: 'Cell address, such as A1' },
      url: { type: 'string', description: 'Hyperlink URL' },
      text: { type: 'string', description: 'Display text. Defaults to the URL' },
      sheet: { type: 'string', description: 'Worksheet name. Defaults to the active worksheet' },
    },
    required: ['cell', 'url'],
  },
};

export const setHyperlinkHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { cell, url, text, sheet } = args as { cell: string; url: string; text?: string; sheet?: string };
  try {
    const response = await wpsClient.executeMethod<{ message: string }>(
      'setHyperlink',
      { cell, url, text, sheet },
      WpsAppType.SPREADSHEET
    );
    if (!response.success) {
      return { id: uuidv4(), success: false, content: [{ type: 'text', text: ` Failed to set the hyperlink: ${response.error}` }], error: response.error };
    }
    return { id: uuidv4(), success: true, content: [{ type: 'text', text: ` Hyperlink set! Cell: ${cell}, URL: ${url}${text ? `, display text: ${text}` : ''}` }] };
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return { id: uuidv4(), success: false, content: [{ type: 'text', text: ` Error setting the hyperlink: ${errMsg}` }], error: errMsg };
  }
};

/**
 * Export all comment and protection Tools
 */
export const commentProtectTools: RegisteredTool[] = [
  { definition: deleteCellCommentDefinition, handler: deleteCellCommentHandler },
  { definition: getCellCommentsDefinition, handler: getCellCommentsHandler },
  { definition: unprotectSheetDefinition, handler: unprotectSheetHandler },
  { definition: lockCellsDefinition, handler: lockCellsHandler },
  { definition: setArrayFormulaDefinition, handler: setArrayFormulaHandler },
  { definition: insertExcelImageDefinition, handler: insertExcelImageHandler },
  { definition: setHyperlinkDefinition, handler: setHyperlinkHandler },
];

export default commentProtectTools;
