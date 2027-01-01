/**
 * Input: data tool parameters
 * Output: read, write and cleaning results
 * Pos: Excel data tools. If you change this file, update this header and the README in its folder.
 * Excel data tools - reading, writing and cleaning
 * Reads, writes, deduplicates, trims and standardises data
 *
 * Contains:
 * - wps_excel_read_range: read data from a range
 * - wps_excel_write_range: write data to a range
 * - wps_excel_clean_data: clean data (core feature)
 * - wps_excel_remove_duplicates: remove duplicate rows
 * - wps_excel_sort_range: sort a range
 * - wps_excel_find_replace: find and replace content
 * - wps_excel_insert_row: Insert rows
 * - wps_excel_add_comment: Add a comment to a cell
 * - wps_excel_protect_sheet: protect or unprotect a worksheet
 * - wps_excel_set_conditional_format: Set conditional formatting
 * - wps_excel_protect_workbook: protect or unprotect a workbook
 * - wps_excel_set_zoom: Set the worksheet zoom level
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
 * Read the cells in a range
 */
export const readRangeDefinition: ToolDefinition = {
  name: 'wps_excel_read_range',
  description: 'Read the cells in an Excel range and return them as a two-dimensional array.',
  category: ToolCategory.SPREADSHEET,
  inputSchema: {
    type: 'object',
    properties: {
      range: {
        type: 'string',
        description: 'Range to read, such as A1:C10, B2:D5',
      },
      sheet: {
        type: 'string',
        description: 'Worksheet name. Defaults to the active worksheet',
      },
      include_header: {
        type: 'boolean',
        description: 'Whether to return the first row as headers, default false',
      },
    },
    required: ['range'],
  },
};

export const readRangeHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { range, sheet, include_header } = args as {
    range: string;
    sheet?: string;
    include_header?: boolean;
  };

  try {
    const response = await wpsClient.getRangeData(sheet || 0, range);

    if (!response || response.length === 0) {
      return {
        id: uuidv4(),
        success: true,
        content: [
          {
            type: 'text',
            text: ` Range ${range} is empty `,
          },
        ],
      };
    }

    // Format the output
    let output = ` Data in range ${range} (${response.length} rows x ${response[0]?.length || 0} columns):\n\n`;

    if (include_header && response.length > 0) {
      const headers = response[0] as unknown[];
      output += ` Headers: ${headers.join(' | ')}\n`;
      output += '-'.repeat(50) + '\n';

      for (let i = 1; i < response.length; i++) {
        output += ` Row ${i}: ${(response[i] as unknown[]).join(' | ')}\n`;
      }
    } else {
      response.forEach((row, index) => {
        output += ` Row ${index + 1}: ${(row as unknown[]).join(' | ')}\n`;
      });
    }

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
      content: [{ type: 'text', text: ` Error reading data: ${errMsg}` }],
      error: errMsg,
    };
  }
};

/**
 * Write data to a range
 * Writing in bulk is much faster than cell by cell
 */
export const writeRangeDefinition: ToolDefinition = {
  name: 'wps_excel_write_range',
  description: 'Write data to an Excel range. The data is a two-dimensional array and fills right and down from the given cell.',
  category: ToolCategory.SPREADSHEET,
  inputSchema: {
    type: 'object',
    properties: {
      range: {
        type: 'string',
        description: 'Start cell address, such as A1, B2',
      },
      data: {
        type: 'array',
        description: 'Two-dimensional array, such as [["Name","Age"],["Ali",25],["Siti",30]]',
        items: {
          type: 'array',
          items: {
            type: 'string',
          },
        },
      },
      sheet: {
        type: 'string',
        description: 'Worksheet name. Defaults to the active worksheet',
      },
    },
    required: ['range', 'data'],
  },
};

export const writeRangeHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { range, data, sheet } = args as {
    range: string;
    data: unknown[][];
    sheet?: string;
  };

  // Validate the data
  if (!Array.isArray(data) || data.length === 0) {
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: 'The data cannot be empty. Provide a valid two-dimensional array' }],
      error: 'Data is empty',
    };
  }

  try {
    const success = await wpsClient.setRangeData(sheet || 0, range, data);

    if (success) {
      return {
        id: uuidv4(),
        success: true,
        content: [
          {
            type: 'text',
            text: ` Data written!\nStart: ${range}\nSize: ${data.length} rows x ${data[0]?.length || 0} columns `,
          },
        ],
      };
    } else {
      return {
        id: uuidv4(),
        success: false,
        content: [{ type: 'text', text: 'Failed to write data' }],
        error: 'Write failed',
      };
    }
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Error writing data: ${errMsg}` }],
      error: errMsg,
    };
  }
};

/**
 * Data cleaning tool
 * Cleans data, with several operations combined if needed
 */
export const cleanDataDefinition: ToolDefinition = {
  name: 'wps_excel_clean_data',
  description: ` Clean data, with several operations combined if needed.

Use for:
- "Remove the spaces around the text in column A" -> use trim
- "Make all dates year-month-day" -> use unify_date
- "Delete empty rows" -> use remove_empty_rows

Supported operations:
- trim: remove leading and trailing spaces
- remove_duplicates: remove duplicate rows
- unify_date: standardise dates as yyyy-mm-dd
- remove_empty_rows: remove empty rows `,
  category: ToolCategory.SPREADSHEET,
  inputSchema: {
    type: 'object',
    properties: {
      range: {
        type: 'string',
        description: 'Data range to clean, such as A1:D100',
      },
      operations: {
        type: 'array',
        description: 'Cleaning operations to run',
        items: {
          type: 'string',
          enum: ['trim', 'remove_duplicates', 'unify_date', 'remove_empty_rows'],
        },
      },
      sheet: {
        type: 'string',
        description: 'Worksheet name. Defaults to the active worksheet',
      },
    },
    required: ['range', 'operations'],
  },
};

export const cleanDataHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { range, operations, sheet } = args as {
    range: string;
    operations: string[];
    sheet?: string;
  };

  // Validate the operation list
  const validOperations = ['trim', 'remove_duplicates', 'unify_date', 'remove_empty_rows'];
  const invalidOps = operations.filter((op) => !validOperations.includes(op));

  if (invalidOps.length > 0) {
    return {
      id: uuidv4(),
      success: false,
      content: [
        {
          type: 'text',
          text: ` Unsupported operations: ${invalidOps.join(', ')}\nSupported operations: ${validOperations.join(', ')}`,
        },
      ],
      error: 'Invalid operation type',
    };
  }

  try {
    const response = await wpsClient.executeMethod<{
      range: string;
      operations: Array<{
        operation: string;
        success: boolean;
        message: string;
      }>;
      message: string;
    }>(
      'cleanData',
      { range, operations, sheet },
      WpsAppType.SPREADSHEET
    );

    if (!response.success || !response.data) {
      return {
        id: uuidv4(),
        success: false,
        content: [{ type: 'text', text: ` Data cleaning failed: ${response.error}` }],
        error: response.error,
      };
    }

    const result = response.data;
    let output = ` Data cleaned!\nRange: ${result.range}\n\nResults:\n`;

    result.operations.forEach((op) => {
      const status = op.success ? 'success' : 'failed';
      output += `- ${op.operation}: ${status} - ${op.message}\n`;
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
      content: [{ type: 'text', text: ` Data cleaning error: ${errMsg}` }],
      error: errMsg,
    };
  }
};

/**
 * remove duplicate rows
 * Separate tool, because it is used so often
 */
export const removeDuplicatesDefinition: ToolDefinition = {
  name: 'wps_excel_remove_duplicates',
  description: 'Remove duplicate rows in a range. You can choose which columns decide a duplicate.',
  category: ToolCategory.SPREADSHEET,
  inputSchema: {
    type: 'object',
    properties: {
      range: {
        type: 'string',
        description: 'Data range to process, such as A1:D100',
      },
      columns: {
        type: 'array',
        description: 'Columns that decide a duplicate, such as ["A", "B"]. Defaults to all columns',
        items: {
          type: 'string',
        },
      },
      has_header: {
        type: 'boolean',
        description: 'Whether the first row is a header, default true',
      },
      sheet: {
        type: 'string',
        description: 'Worksheet name. Defaults to the active worksheet',
      },
    },
    required: ['range'],
  },
};

export const removeDuplicatesHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { range, columns, has_header, sheet } = args as {
    range: string;
    columns?: string[];
    has_header?: boolean;
    sheet?: string;
  };

  try {
    const response = await wpsClient.executeMethod<{
      originalCount: number;
      removedCount: number;
      remainingCount: number;
    }>(
      'removeDuplicates',
      {
        range,
        columns: columns || [],
        hasHeader: has_header !== false, // default true
        sheet,
      },
      WpsAppType.SPREADSHEET
    );

    if (!response.success || !response.data) {
      return {
        id: uuidv4(),
        success: false,
        content: [{ type: 'text', text: ` Failed to remove duplicate rows: ${response.error}` }],
        error: response.error,
      };
    }

    const result = response.data;

    return {
      id: uuidv4(),
      success: true,
      content: [
        {
          type: 'text',
          text: ` Duplicate rows removed!
Original rows: ${result.originalCount}
Rows removed: ${result.removedCount}
Rows left: ${result.remainingCount}`,
        },
      ],
    };
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Error removing duplicate rows: ${errMsg}` }],
      error: errMsg,
    };
  }
};

/**
 * sort a range
 */
export const sortRangeDefinition: ToolDefinition = {
  name: 'wps_excel_sort_range',
  description: 'Sort an Excel range by a given column.',
  category: ToolCategory.SPREADSHEET,
  inputSchema: {
    type: 'object',
    properties: {
      range: { type: 'string', description: 'Range to sort, such as A1:D100' },
      column: { type: 'number', description: 'Column number to sort by (starting from 1)' },
      ascending: { type: 'boolean', description: 'Whether to sort ascending, default true' },
    },
    required: ['range', 'column'],
  },
};

export const sortRangeHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { range, column, ascending } = args as {
    range: string;
    column: number;
    ascending?: boolean;
  };
  try {
    const response = await wpsClient.executeMethod<{ message: string }>(
      'sortRange',
      { range, column, ascending: ascending !== false },
      WpsAppType.SPREADSHEET
    );
    if (!response.success) {
      return { id: uuidv4(), success: false, content: [{ type: 'text', text: ` Sort failed: ${response.error}` }], error: response.error };
    }
    return { id: uuidv4(), success: true, content: [{ type: 'text', text: ` Sorted! Range: ${range}, by column ${column} ${ascending !== false ? 'ascending' : 'descending'}` }] };
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return { id: uuidv4(), success: false, content: [{ type: 'text', text: ` Sort error: ${errMsg}` }], error: errMsg };
  }
};

/**
 * find and replace content
 */
export const findReplaceDefinition: ToolDefinition = {
  name: 'wps_excel_find_replace',
  description: 'Find and replace content in Excel.',
  category: ToolCategory.SPREADSHEET,
  inputSchema: {
    type: 'object',
    properties: {
      find: { type: 'string', description: 'Text to find' },
      replace: { type: 'string', description: 'Replacement text' },
      matchCase: { type: 'boolean', description: 'Whether to match case, default false' },
    },
    required: ['find', 'replace'],
  },
};

export const findReplaceHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { find, replace, matchCase } = args as {
    find: string;
    replace: string;
    matchCase?: boolean;
  };
  try {
    const response = await wpsClient.executeMethod<{ count: number; message: string }>(
      'findReplace',
      { find, replace, matchCase: matchCase || false },
      WpsAppType.SPREADSHEET
    );
    if (!response.success) {
      return { id: uuidv4(), success: false, content: [{ type: 'text', text: ` Find and replace failed: ${response.error}` }], error: response.error };
    }
    const count = response.data?.count || 0;
    return { id: uuidv4(), success: true, content: [{ type: 'text', text: ` Find and replace done! Replaced "${find}" with "${replace}", ${count} replacements ` }] };
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return { id: uuidv4(), success: false, content: [{ type: 'text', text: ` Find and replace error: ${errMsg}` }], error: errMsg };
  }
};

/**
 * Insert rows
 */
export const insertRowDefinition: ToolDefinition = {
  name: 'wps_excel_insert_row',
  description: 'Insert rows in Excel.',
  category: ToolCategory.SPREADSHEET,
  inputSchema: {
    type: 'object',
    properties: {
      row: { type: 'number', description: 'Insert before this row (starting from 1)' },
      count: { type: 'number', description: 'Number of rows to insert, default 1' },
    },
    required: ['row'],
  },
};

export const insertRowHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { row, count } = args as { row: number; count?: number };
  const insertCount = count || 1;
  try {
    const response = await wpsClient.executeMethod<{ message: string }>(
      'insertRows',
      { row, count: insertCount },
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
 * Add a comment to a cell
 */
export const addCommentDefinition: ToolDefinition = {
  name: 'wps_excel_add_comment',
  description: 'Add a comment to a cell.',
  category: ToolCategory.SPREADSHEET,
  inputSchema: {
    type: 'object',
    properties: {
      cell: { type: 'string', description: 'Cell address, such as A1, B2' },
      comment: { type: 'string', description: 'Comment text' },
    },
    required: ['cell', 'comment'],
  },
};

export const addCommentHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { cell, comment } = args as { cell: string; comment: string };
  try {
    const response = await wpsClient.executeMethod<{ message: string }>(
      'addComment',
      { cell, comment },
      WpsAppType.SPREADSHEET
    );
    if (!response.success) {
      return { id: uuidv4(), success: false, content: [{ type: 'text', text: ` Failed to add the comment: ${response.error}` }], error: response.error };
    }
    return { id: uuidv4(), success: true, content: [{ type: 'text', text: ` Comment added! Cell: ${cell}` }] };
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return { id: uuidv4(), success: false, content: [{ type: 'text', text: ` Error adding the comment: ${errMsg}` }], error: errMsg };
  }
};

/**
 * protect or unprotect a worksheet
 */
export const protectSheetDefinition: ToolDefinition = {
  name: 'wps_excel_protect_sheet',
  description: 'Protect or unprotect a worksheet.',
  category: ToolCategory.SPREADSHEET,
  inputSchema: {
    type: 'object',
    properties: {
      password: { type: 'string', description: 'Protection password (optional)' },
      protect: { type: 'boolean', description: 'Whether to protect, default true' },
    },
    required: [],
  },
};

export const protectSheetHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { password, protect } = args as { password?: string; protect?: boolean };
  const doProtect = protect !== false;
  try {
    const response = await wpsClient.executeMethod<{ message: string }>(
      'protectSheet',
      { password, protect: doProtect },
      WpsAppType.SPREADSHEET
    );
    if (!response.success) {
      return { id: uuidv4(), success: false, content: [{ type: 'text', text: `${doProtect ? 'Protect' : 'Unprotect'} worksheet failed: ${response.error}` }], error: response.error };
    }
    return { id: uuidv4(), success: true, content: [{ type: 'text', text: ` Worksheet ${doProtect ? 'protected' : 'unprotected'}!` }] };
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return { id: uuidv4(), success: false, content: [{ type: 'text', text: `${doProtect ? 'Protect' : 'Unprotect'} worksheet error: ${errMsg}` }], error: errMsg };
  }
};

/**
 * Set conditional formatting
 */
export const setConditionalFormatDefinition: ToolDefinition = {
  name: 'wps_excel_set_conditional_format',
  description: 'Set conditional formatting.',
  category: ToolCategory.SPREADSHEET,
  inputSchema: {
    type: 'object',
    properties: {
      range: { type: 'string', description: 'Range for the conditional formatting, such as A1:D100' },
      condition: { type: 'string', description: 'Condition, such as ">100", "=0", "between(1,10)"' },
      format: { type: 'string', description: 'Format, such as "red_fill", "bold", "green_font"' },
    },
    required: ['range', 'condition', 'format'],
  },
};

export const setConditionalFormatHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { range, condition, format } = args as { range: string; condition: string; format: string };
  try {
    const response = await wpsClient.executeMethod<{ message: string }>(
      'addConditionalFormat',
      { range, condition, format },
      WpsAppType.SPREADSHEET
    );
    if (!response.success) {
      return { id: uuidv4(), success: false, content: [{ type: 'text', text: ` Failed to set conditional formatting: ${response.error}` }], error: response.error };
    }
    return { id: uuidv4(), success: true, content: [{ type: 'text', text: ` Conditional formatting set! Range: ${range}, condition: ${condition}, format: ${format}` }] };
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return { id: uuidv4(), success: false, content: [{ type: 'text', text: ` Error setting conditional formatting: ${errMsg}` }], error: errMsg };
  }
};

/**
 * protect or unprotect a workbook
 */
export const protectWorkbookDefinition: ToolDefinition = {
  name: 'wps_excel_protect_workbook',
  description: 'Protect or unprotect the workbook so its structure cannot change (such as adding or deleting worksheets).',
  category: ToolCategory.SPREADSHEET,
  inputSchema: {
    type: 'object',
    properties: {
      password: { type: 'string', description: 'Protection password' },
      protect: { type: 'boolean', description: 'Whether to protect: true to protect, false to unprotect' },
    },
    required: ['password', 'protect'],
  },
};

export const protectWorkbookHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { password, protect } = args as { password: string; protect: boolean };
  try {
    const response = await wpsClient.executeMethod<{ message: string }>(
      'protectWorkbook',
      { password, protect },
      WpsAppType.SPREADSHEET
    );
    if (!response.success) {
      return { id: uuidv4(), success: false, content: [{ type: 'text', text: `${protect ? 'Protect' : 'Unprotect'} workbook failed: ${response.error}` }], error: response.error };
    }
    return { id: uuidv4(), success: true, content: [{ type: 'text', text: ` Workbook ${protect ? 'protected' : 'unprotected'}!` }] };
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return { id: uuidv4(), success: false, content: [{ type: 'text', text: `${protect ? 'Protect' : 'Unprotect'} workbook error: ${errMsg}` }], error: errMsg };
  }
};

/**
 * Set the worksheet zoom level
 */
export const setZoomDefinition: ToolDefinition = {
  name: 'wps_excel_set_zoom',
  description: 'Set the zoom level of the current worksheet (10-400%).',
  category: ToolCategory.SPREADSHEET,
  inputSchema: {
    type: 'object',
    properties: {
      percent: { type: 'number', description: 'Zoom percentage, from 10-400' },
    },
    required: ['percent'],
  },
};

export const setZoomHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { percent } = args as { percent: number };
  if (percent < 10 || percent > 400) {
    return { id: uuidv4(), success: false, content: [{ type: 'text', text: 'The zoom level must be between 10 and 400' }], error: 'Zoom level out of range' };
  }
  try {
    const response = await wpsClient.executeMethod<{ message: string }>(
      'setZoom', // NOTE: macOS not implemented, Windows only
      { percent },
      WpsAppType.SPREADSHEET
    );
    if (!response.success) {
      return { id: uuidv4(), success: false, content: [{ type: 'text', text: ` Failed to set the zoom level: ${response.error}` }], error: response.error };
    }
    return { id: uuidv4(), success: true, content: [{ type: 'text', text: ` Zoom level set to ${percent}%` }] };
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return { id: uuidv4(), success: false, content: [{ type: 'text', text: ` Error setting the zoom level: ${errMsg}` }], error: errMsg };
  }
};

/**
 * Export all data Tools
 */
export const dataTools: RegisteredTool[] = [
  { definition: readRangeDefinition, handler: readRangeHandler },
  { definition: writeRangeDefinition, handler: writeRangeHandler },
  { definition: cleanDataDefinition, handler: cleanDataHandler },
  { definition: removeDuplicatesDefinition, handler: removeDuplicatesHandler },
  { definition: sortRangeDefinition, handler: sortRangeHandler },
  { definition: findReplaceDefinition, handler: findReplaceHandler },
  { definition: insertRowDefinition, handler: insertRowHandler },
  { definition: addCommentDefinition, handler: addCommentHandler },
  { definition: protectSheetDefinition, handler: protectSheetHandler },
  { definition: setConditionalFormatDefinition, handler: setConditionalFormatHandler },
  { definition: protectWorkbookDefinition, handler: protectWorkbookHandler },
  { definition: setZoomDefinition, handler: setZoomHandler },
];

export default dataTools;
