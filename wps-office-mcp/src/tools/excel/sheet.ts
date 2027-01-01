/**
 * Input: worksheet tool parameters
 * Output: worksheet results
 * Pos: Excel worksheet tools. If you change this file, update this header and the README in its folder.
 * Excel worksheet Tools
 * Creates, deletes, renames, copies, moves and switches worksheets
 *
 * Contains:
 * - wps_excel_create_sheet: create a worksheet
 * - wps_excel_delete_sheet: delete a worksheet
 * - wps_excel_rename_sheet: Rename a worksheet
 * - wps_excel_copy_sheet: Copy a worksheet
 * - wps_excel_get_sheet_list: List the worksheets
 * - wps_excel_switch_sheet: switch worksheet
 * - wps_excel_move_sheet: Move a worksheet
 * - wps_excel_get_selection: Get the current selection
 * - wps_excel_delete_row: delete rows
 * - wps_excel_insert_column: Insert columns
 * - wps_excel_delete_column: delete columns
 * - wps_excel_freeze_panes: Freeze or unfreeze panes
 * - wps_excel_auto_fill: auto-fill a range of cells
 * - wps_excel_set_named_range: set a named range
 * - wps_excel_hide_column: hide or show columns
 * - wps_excel_auto_sum: auto-sum columns or rows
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
 * create a worksheet
 */
export const createSheetDefinition: ToolDefinition = {
  name: 'wps_excel_create_sheet',
  description: 'Create a worksheet in the current workbook, with an optional name and position.',
  category: ToolCategory.SPREADSHEET,
  inputSchema: {
    type: 'object',
    properties: {
      name: {
        type: 'string',
        description: 'Name of the new worksheet',
      },
      position: {
        type: 'number',
        description: 'Position index (starting from 0). Added at the end if left out',
      },
    },
    required: ['name'],
  },
};

export const createSheetHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { name, position } = args as {
    name: string;
    position?: number;
  };

  try {
    const response = await wpsClient.executeMethod<{
      name: string;
      index: number;
    }>(
      'createSheet',
      { name, position },
      WpsAppType.SPREADSHEET
    );

    if (!response.success || !response.data) {
      return {
        id: uuidv4(),
        success: false,
        content: [{ type: 'text', text: ` Failed to create the worksheet: ${response.error}` }],
        error: response.error,
      };
    }

    return {
      id: uuidv4(),
      success: true,
      content: [
        {
          type: 'text',
          text: ` Worksheet created!\nName: ${response.data.name}\nPosition: ${response.data.index + 1}`,
        },
      ],
    };
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Error creating the worksheet: ${errMsg}` }],
      error: errMsg,
    };
  }
};

/**
 * delete a worksheet
 */
export const deleteSheetDefinition: ToolDefinition = {
  name: 'wps_excel_delete_sheet',
  description: 'Delete a worksheet from the current workbook. Note: this cannot be undone.',
  category: ToolCategory.SPREADSHEET,
  inputSchema: {
    type: 'object',
    properties: {
      name: {
        type: 'string',
        description: 'Name of the worksheet to delete',
      },
    },
    required: ['name'],
  },
};

export const deleteSheetHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { name } = args as { name: string };

  try {
    const response = await wpsClient.executeMethod<{
      deleted: string;
    }>(
      'deleteSheet',
      { name },
      WpsAppType.SPREADSHEET
    );

    if (!response.success) {
      return {
        id: uuidv4(),
        success: false,
        content: [{ type: 'text', text: ` Failed to delete the worksheet: ${response.error}` }],
        error: response.error,
      };
    }

    return {
      id: uuidv4(),
      success: true,
      content: [
        {
          type: 'text',
          text: ` Worksheet "${name}" deleted `,
        },
      ],
    };
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Error deleting the worksheet: ${errMsg}` }],
      error: errMsg,
    };
  }
};

/**
 * Rename a worksheet
 */
export const renameSheetDefinition: ToolDefinition = {
  name: 'wps_excel_rename_sheet',
  description: 'Rename a worksheet in the current workbook.',
  category: ToolCategory.SPREADSHEET,
  inputSchema: {
    type: 'object',
    properties: {
      oldName: {
        type: 'string',
        description: 'Current worksheet name',
      },
      newName: {
        type: 'string',
        description: 'New worksheet name',
      },
    },
    required: ['oldName', 'newName'],
  },
};

export const renameSheetHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { oldName, newName } = args as {
    oldName: string;
    newName: string;
  };

  try {
    const response = await wpsClient.executeMethod<{
      oldName: string;
      newName: string;
    }>(
      'renameSheet',
      { oldName, newName },
      WpsAppType.SPREADSHEET
    );

    if (!response.success) {
      return {
        id: uuidv4(),
        success: false,
        content: [{ type: 'text', text: ` Failed to rename the worksheet: ${response.error}` }],
        error: response.error,
      };
    }

    return {
      id: uuidv4(),
      success: true,
      content: [
        {
          type: 'text',
          text: ` Worksheet renamed!\n"${oldName}" → "${newName}"`,
        },
      ],
    };
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Error renaming the worksheet: ${errMsg}` }],
      error: errMsg,
    };
  }
};

/**
 * Copy a worksheet
 */
export const copySheetDefinition: ToolDefinition = {
  name: 'wps_excel_copy_sheet',
  description: 'Copy a worksheet in the current workbook, with an optional new name and position.',
  category: ToolCategory.SPREADSHEET,
  inputSchema: {
    type: 'object',
    properties: {
      name: {
        type: 'string',
        description: 'Name of the worksheet to copy',
      },
      newName: {
        type: 'string',
        description: 'Name of the copy. Generated if left out',
      },
      position: {
        type: 'number',
        description: 'Position index (starting from 0). Added at the end if left out',
      },
    },
    required: ['name'],
  },
};

export const copySheetHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { name, newName, position } = args as {
    name: string;
    newName?: string;
    position?: number;
  };

  try {
    const response = await wpsClient.executeMethod<{
      sourceName: string;
      newName: string;
      index: number;
    }>(
      'copySheet',
      { name, newName, position },
      WpsAppType.SPREADSHEET
    );

    if (!response.success || !response.data) {
      return {
        id: uuidv4(),
        success: false,
        content: [{ type: 'text', text: ` Failed to copy the worksheet: ${response.error}` }],
        error: response.error,
      };
    }

    return {
      id: uuidv4(),
      success: true,
      content: [
        {
          type: 'text',
          text: ` Worksheet copied!\nSource: ${response.data.sourceName}\nNew worksheet: ${response.data.newName}\nPosition: ${response.data.index + 1}`,
        },
      ],
    };
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Error copying the worksheet: ${errMsg}` }],
      error: errMsg,
    };
  }
};

/**
 * List the worksheets
 */
export const getSheetListDefinition: ToolDefinition = {
  name: 'wps_excel_get_sheet_list',
  description: 'List all worksheets in the current workbook, with name, index and whether active.',
  category: ToolCategory.SPREADSHEET,
  inputSchema: {
    type: 'object',
    properties: {},
  },
};

export const getSheetListHandler: ToolHandler = async (
  _args: Record<string, unknown>
): Promise<ToolCallResult> => {
  try {
    const response = await wpsClient.executeMethod<{
      sheets: Array<{
        name: string;
        index: number;
        active: boolean;
      }>;
      count: number;
    }>(
      'getSheetList',
      {},
      WpsAppType.SPREADSHEET
    );

    if (!response.success || !response.data) {
      return {
        id: uuidv4(),
        success: false,
        content: [{ type: 'text', text: ` Failed to list the worksheets: ${response.error}` }],
        error: response.error,
      };
    }

    const { sheets, count } = response.data;
    let output = ` The current workbook has ${count} worksheets:\n\n`;

    sheets.forEach((sheet) => {
      const activeFlag = sheet.active ? ' [active]' : '';
      output += `${sheet.index + 1}. ${sheet.name}${activeFlag}\n`;
    });

    return {
      id: uuidv4(),
      success: true,
      content: [{ type: 'text', text: output }],
    };
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Error listing the worksheets: ${errMsg}` }],
      error: errMsg,
    };
  }
};

/**
 * Switch to a worksheet
 */
export const switchSheetDefinition: ToolDefinition = {
  name: 'wps_excel_switch_sheet',
  description: 'Switch to a worksheet and make it the active one.',
  category: ToolCategory.SPREADSHEET,
  inputSchema: {
    type: 'object',
    properties: {
      name: {
        type: 'string',
        description: 'Name of the worksheet to switch to',
      },
    },
    required: ['name'],
  },
};

export const switchSheetHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { name } = args as { name: string };

  try {
    const response = await wpsClient.executeMethod<{
      activatedSheet: string;
    }>(
      'switchSheet',
      { name },
      WpsAppType.SPREADSHEET
    );

    if (!response.success) {
      return {
        id: uuidv4(),
        success: false,
        content: [{ type: 'text', text: ` Failed to switch worksheet: ${response.error}` }],
        error: response.error,
      };
    }

    return {
      id: uuidv4(),
      success: true,
      content: [
        {
          type: 'text',
          text: ` Switched to worksheet "${name}"`,
        },
      ],
    };
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Error switching worksheet: ${errMsg}` }],
      error: errMsg,
    };
  }
};

/**
 * Move a worksheet to a position
 */
export const moveSheetDefinition: ToolDefinition = {
  name: 'wps_excel_move_sheet',
  description: 'Move a worksheet to a new position.',
  category: ToolCategory.SPREADSHEET,
  inputSchema: {
    type: 'object',
    properties: {
      name: {
        type: 'string',
        description: 'Name of the worksheet to move',
      },
      position: {
        type: 'number',
        description: 'Target position index (starting from 0)',
      },
    },
    required: ['name', 'position'],
  },
};

export const moveSheetHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { name, position } = args as {
    name: string;
    position: number;
  };

  try {
    const response = await wpsClient.executeMethod<{
      name: string;
      newPosition: number;
    }>(
      'moveSheet',
      { name, position },
      WpsAppType.SPREADSHEET
    );

    if (!response.success) {
      return {
        id: uuidv4(),
        success: false,
        content: [{ type: 'text', text: ` Failed to move the worksheet: ${response.error}` }],
        error: response.error,
      };
    }

    return {
      id: uuidv4(),
      success: true,
      content: [
        {
          type: 'text',
          text: ` Worksheet "${name}" moved to position ${position + 1}`,
        },
      ],
    };
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Error moving the worksheet: ${errMsg}` }],
      error: errMsg,
    };
  }
};

/**
 * get information about the current selection
 */
export const getSelectionDefinition: ToolDefinition = {
  name: 'wps_excel_get_selection',
  description: 'Get information about the current Excel selection, including address and number of rows and columns.',
  category: ToolCategory.SPREADSHEET,
  inputSchema: {
    type: 'object',
    properties: {},
  },
};

export const getSelectionHandler: ToolHandler = async (
  _args: Record<string, unknown>
): Promise<ToolCallResult> => {
  try {
    const response = await wpsClient.executeMethod<{
      address: string;
      rowCount: number;
      columnCount: number;
      sheet: string;
    }>(
      'getSelection',
      {},
      WpsAppType.SPREADSHEET
    );

    if (!response.success || !response.data) {
      return {
        id: uuidv4(),
        success: false,
        content: [{ type: 'text', text: ` Failed to get the selection: ${response.error}` }],
        error: response.error,
      };
    }

    const { address, rowCount, columnCount, sheet } = response.data;

    return {
      id: uuidv4(),
      success: true,
      content: [
        {
          type: 'text',
          text: ` Current selection:\nWorksheet: ${sheet}\nRange: ${address}\nRows: ${rowCount}\nColumns: ${columnCount}`,
        },
      ],
    };
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Error getting the selection: ${errMsg}` }],
      error: errMsg,
    };
  }
};

/**
 * delete rows
 */
export const deleteRowDefinition: ToolDefinition = {
  name: 'wps_excel_delete_row',
  description: 'Delete rows, given a start row and number of rows.',
  category: ToolCategory.SPREADSHEET,
  inputSchema: {
    type: 'object',
    properties: {
      row: {
        type: 'number',
        description: 'First row to delete (starting from 1)',
      },
      count: {
        type: 'number',
        description: 'Number of rows to delete, default 1',
      },
    },
    required: ['row'],
  },
};

export const deleteRowHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { row, count = 1 } = args as { row: number; count?: number };

  try {
    const response = await wpsClient.executeMethod<{
      deletedRows: number;
    }>(
      'deleteRows',
      { row, count },
      WpsAppType.SPREADSHEET
    );

    if (!response.success) {
      return {
        id: uuidv4(),
        success: false,
        content: [{ type: 'text', text: ` Failed to delete rows: ${response.error}` }],
        error: response.error,
      };
    }

    return {
      id: uuidv4(),
      success: true,
      content: [
        {
          type: 'text',
          text: ` Deleted ${count} rows starting at row ${row}`,
        },
      ],
    };
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Error deleting rows: ${errMsg}` }],
      error: errMsg,
    };
  }
};

/**
 * Insert columns
 */
export const insertColumnDefinition: ToolDefinition = {
  name: 'wps_excel_insert_column',
  description: 'Insert columns at a position, given a start column and number of columns.',
  category: ToolCategory.SPREADSHEET,
  inputSchema: {
    type: 'object',
    properties: {
      column: {
        type: 'number',
        description: 'Column number to insert at (starting from 1)',
      },
      count: {
        type: 'number',
        description: 'Number of columns to insert, default 1',
      },
    },
    required: ['column'],
  },
};

export const insertColumnHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { column, count = 1 } = args as { column: number; count?: number };

  try {
    const response = await wpsClient.executeMethod<{
      insertedColumns: number;
    }>(
      'insertColumns',
      { column, count },
      WpsAppType.SPREADSHEET
    );

    if (!response.success) {
      return {
        id: uuidv4(),
        success: false,
        content: [{ type: 'text', text: ` Failed to insert columns: ${response.error}` }],
        error: response.error,
      };
    }

    return {
      id: uuidv4(),
      success: true,
      content: [
        {
          type: 'text',
          text: ` Inserted ${count} columns at column ${column}`,
        },
      ],
    };
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Error inserting columns: ${errMsg}` }],
      error: errMsg,
    };
  }
};

/**
 * delete columns
 */
export const deleteColumnDefinition: ToolDefinition = {
  name: 'wps_excel_delete_column',
  description: 'Delete columns, given a start column and number of columns.',
  category: ToolCategory.SPREADSHEET,
  inputSchema: {
    type: 'object',
    properties: {
      column: {
        type: 'number',
        description: 'First column to delete (starting from 1)',
      },
      count: {
        type: 'number',
        description: 'Number of columns to delete, default 1',
      },
    },
    required: ['column'],
  },
};

export const deleteColumnHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { column, count = 1 } = args as { column: number; count?: number };

  try {
    const response = await wpsClient.executeMethod<{
      deletedColumns: number;
    }>(
      'deleteColumns',
      { column, count },
      WpsAppType.SPREADSHEET
    );

    if (!response.success) {
      return {
        id: uuidv4(),
        success: false,
        content: [{ type: 'text', text: ` Failed to delete columns: ${response.error}` }],
        error: response.error,
      };
    }

    return {
      id: uuidv4(),
      success: true,
      content: [
        {
          type: 'text',
          text: ` Deleted ${count} columns starting at column ${column}`,
        },
      ],
    };
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Error deleting columns: ${errMsg}` }],
      error: errMsg,
    };
  }
};

/**
 * Freeze or unfreeze panes
 */
export const freezePanesDefinition: ToolDefinition = {
  name: 'wps_excel_freeze_panes',
  description: 'Freeze or unfreeze panes at a given row and column.',
  category: ToolCategory.SPREADSHEET,
  inputSchema: {
    type: 'object',
    properties: {
      row: {
        type: 'number',
        description: 'Freeze up to this row (starting from 1). Rows are not frozen if left out',
      },
      column: {
        type: 'number',
        description: 'Freeze up to this column (starting from 1). Columns are not frozen if left out',
      },
      freeze: {
        type: 'boolean',
        description: 'Whether to freeze, default true. Set to false to unfreeze',
      },
    },
  },
};

export const freezePanesHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { row, column, freeze = true } = args as {
    row?: number;
    column?: number;
    freeze?: boolean;
  };

  try {
    const response = await wpsClient.executeMethod<{
      frozen: boolean;
    }>(
      'freezePanes',
      { row, column, freeze },
      WpsAppType.SPREADSHEET
    );

    if (!response.success) {
      return {
        id: uuidv4(),
        success: false,
        content: [{ type: 'text', text: ` Freeze panes failed: ${response.error}` }],
        error: response.error,
      };
    }

    const action = freeze ? 'frozen' : 'unfrozen';
    return {
      id: uuidv4(),
      success: true,
      content: [
        {
          type: 'text',
          text: ` Panes ${action}!${row ? `\nFrozen rows: ${row}` : ''}${column ? `\nFrozen columns: ${column}` : ''}`,
        },
      ],
    };
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Freeze panes error: ${errMsg}` }],
      error: errMsg,
    };
  }
};

/**
 * auto-fill a range of cells
 */
export const autoFillDefinition: ToolDefinition = {
  name: 'wps_excel_auto_fill',
  description: 'Auto-fill a range of cells from the data pattern in a source range.',
  category: ToolCategory.SPREADSHEET,
  inputSchema: {
    type: 'object',
    properties: {
      sourceRange: {
        type: 'string',
        description: 'Source range, such as "A1:A5"',
      },
      targetRange: {
        type: 'string',
        description: 'Target range to fill, such as "A1:A20"',
      },
    },
    required: ['sourceRange', 'targetRange'],
  },
};

export const autoFillHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { sourceRange, targetRange } = args as {
    sourceRange: string;
    targetRange: string;
  };

  try {
    const response = await wpsClient.executeMethod<{
      filled: boolean;
    }>(
      'fillSeries',
      { sourceRange, targetRange },
      WpsAppType.SPREADSHEET
    );

    if (!response.success) {
      return {
        id: uuidv4(),
        success: false,
        content: [{ type: 'text', text: ` Auto-fill failed: ${response.error}` }],
        error: response.error,
      };
    }

    return {
      id: uuidv4(),
      success: true,
      content: [
        {
          type: 'text',
          text: ` Auto-fill done!\nSource: ${sourceRange}\nTarget: ${targetRange}`,
        },
      ],
    };
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Auto-fill error: ${errMsg}` }],
      error: errMsg,
    };
  }
};

/**
 * set a named range
 */
export const setNamedRangeDefinition: ToolDefinition = {
  name: 'wps_excel_set_named_range',
  description: 'Create or update a named range for a range of cells.',
  category: ToolCategory.SPREADSHEET,
  inputSchema: {
    type: 'object',
    properties: {
      name: {
        type: 'string',
        description: 'Name of the named range',
      },
      range: {
        type: 'string',
        description: 'Cell range, such as "A1:D10"',
      },
    },
    required: ['name', 'range'],
  },
};

export const setNamedRangeHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { name, range } = args as {
    name: string;
    range: string;
  };

  try {
    const response = await wpsClient.executeMethod<{
      name: string;
      range: string;
    }>(
      'createNamedRange',
      { name, range },
      WpsAppType.SPREADSHEET
    );

    if (!response.success) {
      return {
        id: uuidv4(),
        success: false,
        content: [{ type: 'text', text: ` Failed to set the named range: ${response.error}` }],
        error: response.error,
      };
    }

    return {
      id: uuidv4(),
      success: true,
      content: [
        {
          type: 'text',
          text: ` Named range set!\nName: ${name}\nRange: ${range}`,
        },
      ],
    };
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Error setting the named range: ${errMsg}` }],
      error: errMsg,
    };
  }
};

/**
 * hide or show columns
 */
export const hideColumnDefinition: ToolDefinition = {
  name: 'wps_excel_hide_column',
  description: 'Hide or show columns, given a start column, number of columns and state.',
  category: ToolCategory.SPREADSHEET,
  inputSchema: {
    type: 'object',
    properties: {
      column: {
        type: 'number',
        description: 'Start column number (starting from 1)',
      },
      count: {
        type: 'number',
        description: 'Number of columns, default 1',
      },
      hide: {
        type: 'boolean',
        description: 'Whether to hide: true to hide, false to show',
      },
    },
    required: ['column', 'count', 'hide'],
  },
};

export const hideColumnHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { column, count = 1, hide } = args as {
    column: number;
    count: number;
    hide: boolean;
  };

  try {
    const response = await wpsClient.executeMethod<{
      column: number;
      count: number;
      hidden: boolean;
    }>(
      'hideColumns',
      { column, count, hide },
      WpsAppType.SPREADSHEET
    );

    if (!response.success) {
      return {
        id: uuidv4(),
        success: false,
        content: [{ type: 'text', text: `${hide ? 'Hide' : 'Show'} columns failed: ${response.error}` }],
        error: response.error,
      };
    }

    const action = hide ? 'Hidden' : 'Shown';
    return {
      id: uuidv4(),
      success: true,
      content: [
        {
          type: 'text',
          text: `${action}: ${count} columns starting at column ${column}`,
        },
      ],
    };
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Error hiding or showing columns: ${errMsg}` }],
      error: errMsg,
    };
  }
};

/**
 * auto-sum columns or rows
 */
export const autoSumDefinition: ToolDefinition = {
  name: 'wps_excel_auto_sum',
  description: 'Auto-sum the columns or rows in a range and write the result to a target cell.',
  category: ToolCategory.SPREADSHEET,
  inputSchema: {
    type: 'object',
    properties: {
      range: {
        type: 'string',
        description: 'Range to sum, such as "A1:A10" or "B2:F2"',
      },
      targetCell: {
        type: 'string',
        description: 'Target cell for the result, such as "A11" or "G2"',
      },
    },
    required: ['range', 'targetCell'],
  },
};

export const autoSumHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { range, targetCell } = args as {
    range: string;
    targetCell: string;
  };

  try {
    const response = await wpsClient.executeMethod<{
      range: string;
      targetCell: string;
      result: number;
    }>(
      'autoSum', // NOTE: macOS not implemented, Windows only
      { range, targetCell },
      WpsAppType.SPREADSHEET
    );

    if (!response.success) {
      return {
        id: uuidv4(),
        success: false,
        content: [{ type: 'text', text: ` Auto-sum failed: ${response.error}` }],
        error: response.error,
      };
    }

    return {
      id: uuidv4(),
      success: true,
      content: [
        {
          type: 'text',
          text: ` Auto-sum done!\nRange: ${range}\nResult written to: ${targetCell}`,
        },
      ],
    };
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Auto-sum error: ${errMsg}` }],
      error: errMsg,
    };
  }
};

/**
 * Export all worksheet Tools
 */
export const sheetTools: RegisteredTool[] = [
  { definition: createSheetDefinition, handler: createSheetHandler },
  { definition: deleteSheetDefinition, handler: deleteSheetHandler },
  { definition: renameSheetDefinition, handler: renameSheetHandler },
  { definition: copySheetDefinition, handler: copySheetHandler },
  { definition: getSheetListDefinition, handler: getSheetListHandler },
  { definition: switchSheetDefinition, handler: switchSheetHandler },
  { definition: moveSheetDefinition, handler: moveSheetHandler },
  { definition: getSelectionDefinition, handler: getSelectionHandler },
  { definition: deleteRowDefinition, handler: deleteRowHandler },
  { definition: insertColumnDefinition, handler: insertColumnHandler },
  { definition: deleteColumnDefinition, handler: deleteColumnHandler },
  { definition: freezePanesDefinition, handler: freezePanesHandler },
  { definition: autoFillDefinition, handler: autoFillHandler },
  { definition: setNamedRangeDefinition, handler: setNamedRangeHandler },
  { definition: hideColumnDefinition, handler: hideColumnHandler },
  { definition: autoSumDefinition, handler: autoSumHandler },
];

export default sheetTools;
