/**
 * Input: formatting tool parameters
 * Output: formatting results
 * Pos: Excel basic formatting tools. If you change this file, update this header and the README in its folder.
 * Excel formatting tools - cell format, borders, merging, column width and row height
 *
 * Contains:
 * - wps_excel_set_cell_format: set the cell format (font, colour, background and more)
 * - wps_excel_set_cell_style: apply a predefined style to cells
 * - wps_excel_set_border: set cell borders
 * - wps_excel_set_number_format: Set the cell number format
 * - wps_excel_merge_cells: merge the cells in a range
 * - wps_excel_unmerge_cells: unmerge cells
 * - wps_excel_set_column_width: Set the column width
 * - wps_excel_set_row_height: Set the row height
 * - wps_excel_hide_row: hide or show rows
 * - wps_excel_set_data_validation: set data validation rules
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

// ============================================================
// 1. wps_excel_set_cell_format - Set cell formatting
// ============================================================

export const setCellFormatDefinition: ToolDefinition = {
  name: 'wps_excel_set_cell_format',
  description: 'Set Excel cell formatting, including font, colour, background, bold, italic and size.',
  category: ToolCategory.SPREADSHEET,
  inputSchema: {
    type: 'object',
    properties: {
      range: {
        type: 'string',
        description: 'Range to format, such as A1:C10, B2:D5',
      },
      format: {
        type: 'object',
        description: 'Format object. May contain bold, italic, fontSize, fontName, fontColor (such as #FF0000), bgColor, underline, strikethrough, horizontalAlignment (left/center/right), verticalAlignment (top/center/bottom), wrapText (wrap text)',
        properties: {
          bold: { type: 'boolean', description: 'Whether bold' },
          italic: { type: 'boolean', description: 'Whether italic' },
          fontSize: { type: 'number', description: 'Font size' },
          fontName: { type: 'string', description: 'Font name, such as Calibri, Arial' },
          fontColor: { type: 'string', description: 'Font colour in hexadecimal, such as #FF0000' },
          bgColor: { type: 'string', description: 'Background colour in hexadecimal, such as #FFFF00' },
          underline: { type: 'boolean', description: 'Whether underlined' },
          strikethrough: { type: 'boolean', description: 'Whether struck through' },
          horizontalAlignment: { type: 'string', description: 'Horizontal alignment', enum: ['left', 'center', 'right'] },
          verticalAlignment: { type: 'string', description: 'Vertical alignment', enum: ['top', 'center', 'bottom'] },
          wrapText: { type: 'boolean', description: 'Whether to wrap text' },
        },
      },
      sheet: {
        type: 'string',
        description: 'Worksheet name. Defaults to the active worksheet',
      },
    },
    required: ['range', 'format'],
  },
};

export const setCellFormatHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { range, format, sheet } = args as {
    range: string;
    format: Record<string, unknown>;
    sheet?: string;
  };

  try {
    const response = await wpsClient.executeMethod(
      'setCellFormat',
      { range, format, sheet },
      WpsAppType.SPREADSHEET
    );

    if (!response.success) {
      return {
        id: uuidv4(),
        success: false,
        content: [{ type: 'text', text: ` Failed to set cell formatting: ${response.error}` }],
        error: response.error,
      };
    }

    const formatDesc = Object.entries(format)
      .map(([key, value]) => `${key}: ${value}`)
      .join(', ');

    return {
      id: uuidv4(),
      success: true,
      content: [
        {
          type: 'text',
          text: ` Cell formatting set!\nRange: ${range}\nFormat: ${formatDesc}`,
        },
      ],
    };
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Error setting cell formatting: ${errMsg}` }],
      error: errMsg,
    };
  }
};

// ============================================================
// 2. wps_excel_set_cell_style - apply a predefined style
// ============================================================

export const setCellStyleDefinition: ToolDefinition = {
  name: 'wps_excel_set_cell_style',
  description: 'Apply a predefined style to Excel cells, such as the built-in heading, emphasis, input and output styles.',
  category: ToolCategory.SPREADSHEET,
  inputSchema: {
    type: 'object',
    properties: {
      range: {
        type: 'string',
        description: 'Range to style, such as A1:C10',
      },
      style: {
        type: 'string',
        description: 'Predefined style name as shown in WPS. The names follow the WPS display language, such as Heading 1, Good, Bad, Neutral, Input, Output, Calculation, Check Cell, Explanatory Text, Total',
      },
      sheet: {
        type: 'string',
        description: 'Worksheet name. Defaults to the active worksheet',
      },
    },
    required: ['range', 'style'],
  },
};

export const setCellStyleHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { range, style, sheet } = args as {
    range: string;
    style: string;
    sheet?: string;
  };

  try {
    const response = await wpsClient.executeMethod(
      'setCellStyle',
      { range, style, sheet },
      WpsAppType.SPREADSHEET
    );

    if (!response.success) {
      return {
        id: uuidv4(),
        success: false,
        content: [{ type: 'text', text: ` Failed to apply the style: ${response.error}` }],
        error: response.error,
      };
    }

    return {
      id: uuidv4(),
      success: true,
      content: [
        {
          type: 'text',
          text: ` Style applied!\nRange: ${range}\nStyle: ${style}`,
        },
      ],
    };
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Error applying the style: ${errMsg}` }],
      error: errMsg,
    };
  }
};

// ============================================================
// 3. wps_excel_set_border - set cell borders
// ============================================================

export const setBorderDefinition: ToolDefinition = {
  name: 'wps_excel_set_border',
  description: 'Set Excel cell borders, with a choice of weight, position and colour.',
  category: ToolCategory.SPREADSHEET,
  inputSchema: {
    type: 'object',
    properties: {
      range: {
        type: 'string',
        description: 'Range for the borders, such as A1:C10',
      },
      borderStyle: {
        type: 'string',
        description: 'Border line style',
        enum: ['thin', 'medium', 'thick', 'double', 'none'],
      },
      position: {
        type: 'string',
        description: 'Border position, default all',
        enum: ['all', 'top', 'bottom', 'left', 'right', 'outline'],
      },
      color: {
        type: 'string',
        description: 'Border colour in hexadecimal such as #000000, black by default',
      },
      sheet: {
        type: 'string',
        description: 'Worksheet name. Defaults to the active worksheet',
      },
    },
    required: ['range', 'borderStyle'],
  },
};

export const setBorderHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { range, borderStyle, position, color, sheet } = args as {
    range: string;
    borderStyle: string;
    position?: string;
    color?: string;
    sheet?: string;
  };

  try {
    const response = await wpsClient.executeMethod(
      'setBorder',
      {
        range,
        borderStyle,
        position: position || 'all',
        color: color || '#000000',
        sheet,
      },
      WpsAppType.SPREADSHEET
    );

    if (!response.success) {
      return {
        id: uuidv4(),
        success: false,
        content: [{ type: 'text', text: ` Failed to set borders: ${response.error}` }],
        error: response.error,
      };
    }

    return {
      id: uuidv4(),
      success: true,
      content: [
        {
          type: 'text',
          text: ` Borders set!\nRange: ${range}\nStyle: ${borderStyle}\nPosition: ${position || 'all'}\nColour: ${color || '#000000'}`,
        },
      ],
    };
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Error setting borders: ${errMsg}` }],
      error: errMsg,
    };
  }
};

// ============================================================
// 4. wps_excel_set_number_format - Set the number format
// ============================================================

export const setNumberFormatDefinition: ToolDefinition = {
  name: 'wps_excel_set_number_format',
  description: ` Set the number format of Excel cells.

Common format codes:
- #,##0.00 - thousands separator + 2 decimals
- 0.00% - percentage
- yyyy-mm-dd - date
- ¥#,##0.00 - Chinese yuan
- $#,##0.00 - US dollars
- 0.00E+00 - scientific notation
- @ - text `,
  category: ToolCategory.SPREADSHEET,
  inputSchema: {
    type: 'object',
    properties: {
      range: {
        type: 'string',
        description: 'Range to format, such as A1:C10',
      },
      format: {
        type: 'string',
        description: 'Number format code, such as #,##0.00, 0.00%, yyyy-mm-dd',
      },
      sheet: {
        type: 'string',
        description: 'Worksheet name. Defaults to the active worksheet',
      },
    },
    required: ['range', 'format'],
  },
};

export const setNumberFormatHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { range, format, sheet } = args as {
    range: string;
    format: string;
    sheet?: string;
  };

  try {
    const response = await wpsClient.executeMethod(
      'setNumberFormat',
      { range, format, sheet },
      WpsAppType.SPREADSHEET
    );

    if (!response.success) {
      return {
        id: uuidv4(),
        success: false,
        content: [{ type: 'text', text: ` Failed to set the number format: ${response.error}` }],
        error: response.error,
      };
    }

    return {
      id: uuidv4(),
      success: true,
      content: [
        {
          type: 'text',
          text: ` Number format set!\nRange: ${range}\nFormat: ${format}`,
        },
      ],
    };
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Error setting the number format: ${errMsg}` }],
      error: errMsg,
    };
  }
};

// ============================================================
// 5. wps_excel_merge_cells - Merge cells
// ============================================================

export const mergeCellsDefinition: ToolDefinition = {
  name: 'wps_excel_merge_cells',
  description: 'Merge the cells in an Excel range. The value of the top-left cell is kept.',
  category: ToolCategory.SPREADSHEET,
  inputSchema: {
    type: 'object',
    properties: {
      range: {
        type: 'string',
        description: 'Range to merge, such as A1:C3',
      },
      sheet: {
        type: 'string',
        description: 'Worksheet name. Defaults to the active worksheet',
      },
    },
    required: ['range'],
  },
};

export const mergeCellsHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { range, sheet } = args as {
    range: string;
    sheet?: string;
  };

  try {
    const response = await wpsClient.executeMethod(
      'mergeCells',
      { range, sheet },
      WpsAppType.SPREADSHEET
    );

    if (!response.success) {
      return {
        id: uuidv4(),
        success: false,
        content: [{ type: 'text', text: ` Failed to merge cells: ${response.error}` }],
        error: response.error,
      };
    }

    return {
      id: uuidv4(),
      success: true,
      content: [
        {
          type: 'text',
          text: ` Cells merged!\nRange: ${range}`,
        },
      ],
    };
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Error merging cells: ${errMsg}` }],
      error: errMsg,
    };
  }
};

// ============================================================
// 6. wps_excel_unmerge_cells - unmerge cells
// ============================================================

export const unmergeCellsDefinition: ToolDefinition = {
  name: 'wps_excel_unmerge_cells',
  description: 'Unmerge merged Excel cells back into separate cells.',
  category: ToolCategory.SPREADSHEET,
  inputSchema: {
    type: 'object',
    properties: {
      range: {
        type: 'string',
        description: 'Merged range to unmerge, such as A1:C3',
      },
      sheet: {
        type: 'string',
        description: 'Worksheet name. Defaults to the active worksheet',
      },
    },
    required: ['range'],
  },
};

export const unmergeCellsHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { range, sheet } = args as {
    range: string;
    sheet?: string;
  };

  try {
    const response = await wpsClient.executeMethod(
      'unmergeCells',
      { range, sheet },
      WpsAppType.SPREADSHEET
    );

    if (!response.success) {
      return {
        id: uuidv4(),
        success: false,
        content: [{ type: 'text', text: ` Failed to unmerge cells: ${response.error}` }],
        error: response.error,
      };
    }

    return {
      id: uuidv4(),
      success: true,
      content: [
        {
          type: 'text',
          text: ` Cells unmerged!\nRange: ${range}`,
        },
      ],
    };
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Error unmerging cells: ${errMsg}` }],
      error: errMsg,
    };
  }
};

// ============================================================
// 7. wps_excel_set_column_width - Set the column width
// ============================================================

export const setColumnWidthDefinition: ToolDefinition = {
  name: 'wps_excel_set_column_width',
  description: 'Set the width of Excel columns. Supports one or several adjacent columns.',
  category: ToolCategory.SPREADSHEET,
  inputSchema: {
    type: 'object',
    properties: {
      column: {
        type: 'string',
        description: 'Column, such as A (one column) or A:C (adjacent columns)',
      },
      width: {
        type: 'number',
        description: 'Column width (in characters), such as 15, 20',
      },
      sheet: {
        type: 'string',
        description: 'Worksheet name. Defaults to the active worksheet',
      },
    },
    required: ['column', 'width'],
  },
};

export const setColumnWidthHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { column, width, sheet } = args as {
    column: string;
    width: number;
    sheet?: string;
  };

  if (width <= 0) {
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: 'The column width must be greater than 0' }],
      error: 'Invalid column width',
    };
  }

  try {
    const response = await wpsClient.executeMethod(
      'setColumnWidth',
      { column, width, sheet },
      WpsAppType.SPREADSHEET
    );

    if (!response.success) {
      return {
        id: uuidv4(),
        success: false,
        content: [{ type: 'text', text: ` Failed to set the column width: ${response.error}` }],
        error: response.error,
      };
    }

    return {
      id: uuidv4(),
      success: true,
      content: [
        {
          type: 'text',
          text: ` Column width set!\nColumn: ${column}\nWidth: ${width}`,
        },
      ],
    };
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Error setting the column width: ${errMsg}` }],
      error: errMsg,
    };
  }
};

// ============================================================
// 8. wps_excel_set_row_height - Set the row height
// ============================================================

export const setRowHeightDefinition: ToolDefinition = {
  name: 'wps_excel_set_row_height',
  description: 'Set the height of an Excel row.',
  category: ToolCategory.SPREADSHEET,
  inputSchema: {
    type: 'object',
    properties: {
      row: {
        type: 'number',
        description: 'Row number, starting from 1',
      },
      height: {
        type: 'number',
        description: 'Row height (in points), such as 20, 30',
      },
      sheet: {
        type: 'string',
        description: 'Worksheet name. Defaults to the active worksheet',
      },
    },
    required: ['row', 'height'],
  },
};

export const setRowHeightHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { row, height, sheet } = args as {
    row: number;
    height: number;
    sheet?: string;
  };

  if (row < 1) {
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: 'The row number must be at least 1' }],
      error: 'Invalid row number',
    };
  }

  if (height <= 0) {
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: 'The row height must be greater than 0' }],
      error: 'Invalid row height',
    };
  }

  try {
    const response = await wpsClient.executeMethod(
      'setRowHeight',
      { row, height, sheet },
      WpsAppType.SPREADSHEET
    );

    if (!response.success) {
      return {
        id: uuidv4(),
        success: false,
        content: [{ type: 'text', text: ` Failed to set the row height: ${response.error}` }],
        error: response.error,
      };
    }

    return {
      id: uuidv4(),
      success: true,
      content: [
        {
          type: 'text',
          text: ` Row height set!\nRow: ${row}\nHeight: ${height}`,
        },
      ],
    };
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Error setting the row height: ${errMsg}` }],
      error: errMsg,
    };
  }
};

// ============================================================
// 9. wps_excel_hide_row - hide or show rows
// ============================================================

export const hideRowDefinition: ToolDefinition = {
  name: 'wps_excel_hide_row',
  description: 'Hide or show Excel rows. Several adjacent rows can be changed at once.',
  category: ToolCategory.SPREADSHEET,
  inputSchema: {
    type: 'object',
    properties: {
      row: {
        type: 'number',
        description: 'Start row number, starting from 1',
      },
      count: {
        type: 'number',
        description: 'Number of adjacent rows, default 1',
      },
      hide: {
        type: 'boolean',
        description: 'Whether to hide: true=hide, false=show, default true',
      },
      sheet: {
        type: 'string',
        description: 'Worksheet name. Defaults to the active worksheet',
      },
    },
    required: ['row'],
  },
};

export const hideRowHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { row, count = 1, hide = true, sheet } = args as {
    row: number;
    count?: number;
    hide?: boolean;
    sheet?: string;
  };

  if (row < 1) {
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: 'The row number must be at least 1' }],
      error: 'Invalid row number',
    };
  }

  try {
    const response = await wpsClient.executeMethod(
      'hideRows',
      { row, count, hide, sheet },
      WpsAppType.SPREADSHEET
    );

    if (!response.success) {
      return {
        id: uuidv4(),
        success: false,
        content: [{ type: 'text', text: `${hide ? 'Hide' : 'Show'} rows failed: ${response.error}` }],
        error: response.error,
      };
    }

    return {
      id: uuidv4(),
      success: true,
      content: [
        {
          type: 'text',
          text: ` Rows ${hide ? 'hidden' : 'shown'}!\nStart row: ${row}\nRows: ${count}`,
        },
      ],
    };
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: `${hide ? 'Hide' : 'Show'} rows error: ${errMsg}` }],
      error: errMsg,
    };
  }
};

// ============================================================
// 10. wps_excel_set_data_validation - set data validation rules
// ============================================================

export const setDataValidationDefinition: ToolDefinition = {
  name: 'wps_excel_set_data_validation',
  description: 'Set data validation rules on Excel cells, such as a dropdown list, number range or date range.',
  category: ToolCategory.SPREADSHEET,
  inputSchema: {
    type: 'object',
    properties: {
      range: {
        type: 'string',
        description: 'Range for the validation, such as A1:A100',
      },
      type: {
        type: 'string',
        description: 'Validation type: list (dropdown), whole (integer), decimal, date, textLength, custom (custom rule)',
      },
      formula: {
        type: 'string',
        description: 'Validation formula. For list, separate values with commas such as "Option 1,Option 2,Option 3". For numbers, "1,100" means a range. For custom, an Excel formula',
      },
      sheet: {
        type: 'string',
        description: 'Worksheet name. Defaults to the active worksheet',
      },
    },
    required: ['range', 'type', 'formula'],
  },
};

export const setDataValidationHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { range, type, formula, sheet } = args as {
    range: string;
    type: string;
    formula: string;
    sheet?: string;
  };

  try {
    const response = await wpsClient.executeMethod(
      'addDataValidation',
      { range, type, formula, sheet },
      WpsAppType.SPREADSHEET
    );

    if (!response.success) {
      return {
        id: uuidv4(),
        success: false,
        content: [{ type: 'text', text: ` Failed to set data validation: ${response.error}` }],
        error: response.error,
      };
    }

    return {
      id: uuidv4(),
      success: true,
      content: [
        {
          type: 'text',
          text: ` Data validation set!\nRange: ${range}\nType: ${type}\nRule: ${formula}`,
        },
      ],
    };
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Error setting data validation: ${errMsg}` }],
      error: errMsg,
    };
  }
};

// ============================================================
// Export all formatting Tools
// ============================================================

export const excelFormatTools: RegisteredTool[] = [
  { definition: setCellFormatDefinition, handler: setCellFormatHandler },
  { definition: setCellStyleDefinition, handler: setCellStyleHandler },
  { definition: setBorderDefinition, handler: setBorderHandler },
  { definition: setNumberFormatDefinition, handler: setNumberFormatHandler },
  { definition: mergeCellsDefinition, handler: mergeCellsHandler },
  { definition: unmergeCellsDefinition, handler: unmergeCellsHandler },
  { definition: setColumnWidthDefinition, handler: setColumnWidthHandler },
  { definition: setRowHeightDefinition, handler: setRowHeightHandler },
  { definition: hideRowDefinition, handler: hideRowHandler },
  { definition: setDataValidationDefinition, handler: setDataValidationHandler },
];

export default excelFormatTools;
