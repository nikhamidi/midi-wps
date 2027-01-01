/**
 * Input: PPT table parameters
 * Output: table results
 * Pos: PPT table tools. If you change this file, update this header and the README in its folder.
 * PPT table tools
 * Inserts tables, reads and writes cells, and sets styles
 *
 * Contains:
 * - wps_ppt_insert_table: Insert a table on a slide
 * - wps_ppt_set_table_cell: set the text of a table cell
 * - wps_ppt_get_table_cell: get the text of a table cell
 * - wps_ppt_set_table_style: Set the overall table style
 * - wps_ppt_set_table_cell_style: Set the style of a table cell
 * - wps_ppt_set_table_row_style: Set the style of a table row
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
 * Insert a table on a slide
 * Number of rows, number of columns and position can be given
 */
export const insertPptTableDefinition: ToolDefinition = {
  name: 'wps_ppt_insert_table',
  description: ` Insert a table on a slide.

You can set:
- Number of rows and columns
- Table position (top-left corner)

Use for:
- "Insert a table with 3 rows and 4 columns on slide 2"
- "Add a table to the current slide"
- "Insert a data table"`,
  category: ToolCategory.PRESENTATION,
  inputSchema: {
    type: 'object',
    properties: {
      slideIndex: {
        type: 'number',
        description: 'Slide number (starting from 1)',
      },
      rows: {
        type: 'number',
        description: 'Number of rows',
      },
      cols: {
        type: 'number',
        description: 'Number of columns',
      },
      left: {
        type: 'number',
        description: 'X position of the top-left corner (points), optional',
      },
      top: {
        type: 'number',
        description: 'Y position of the top-left corner (points), optional',
      },
    },
    required: ['slideIndex', 'rows', 'cols'],
  },
};

export const insertPptTableHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { slideIndex, rows, cols, left, top } = args as {
    slideIndex: number;
    rows: number;
    cols: number;
    left?: number;
    top?: number;
  };

  try {
    const response = await wpsClient.executeMethod<{
      success: boolean;
      message: string;
      tableIndex: number;
    }>(
      'insertPptTable',
      { slideIndex, rows, cols, left, top },
      WpsAppType.PRESENTATION
    );

    if (response.success && response.data) {
      return {
        id: uuidv4(),
        success: true,
        content: [
          {
            type: 'text',
            text: ` Table inserted!\nSlide: ${slideIndex}\nSize: ${rows} rows × ${cols} columns\nTable index: ${response.data.tableIndex}`,
          },
        ],
      };
    } else {
      return {
        id: uuidv4(),
        success: false,
        content: [{ type: 'text', text: ` Failed to insert the table: ${response.error}` }],
        error: response.error,
      };
    }
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Error inserting the table: ${errMsg}` }],
      error: errMsg,
    };
  }
};

/**
 * set the text of a table cell
 * Change the content of a cell
 */
export const setPptTableCellDefinition: ToolDefinition = {
  name: 'wps_ppt_set_table_cell',
  description: ` Set the text of a cell in a PPT table.

Use for:
- "Change row 1, column 2 of the table to 'Sales'"
- "Set the cell text"
- "Fill in the table"`,
  category: ToolCategory.PRESENTATION,
  inputSchema: {
    type: 'object',
    properties: {
      slideIndex: {
        type: 'number',
        description: 'Slide number (starting from 1)',
      },
      tableIndex: {
        type: 'number',
        description: 'Table index (starting from 1)',
      },
      row: {
        type: 'number',
        description: 'Row number (starting from 1)',
      },
      col: {
        type: 'number',
        description: 'Column number (starting from 1)',
      },
      text: {
        type: 'string',
        description: 'Text to set',
      },
    },
    required: ['slideIndex', 'tableIndex', 'row', 'col', 'text'],
  },
};

export const setPptTableCellHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { slideIndex, tableIndex, row, col, text } = args as {
    slideIndex: number;
    tableIndex: number;
    row: number;
    col: number;
    text: string;
  };

  try {
    const response = await wpsClient.executeMethod<{
      success: boolean;
      message: string;
    }>(
      'setPptTableCell',
      { slideIndex, tableIndex, row, col, text },
      WpsAppType.PRESENTATION
    );

    if (response.success) {
      return {
        id: uuidv4(),
        success: true,
        content: [
          {
            type: 'text',
            text: ` Cell text set!\nSlide: ${slideIndex}\nTable: ${tableIndex}\nPosition: row ${row}, column ${col}\nContent: ${text}`,
          },
        ],
      };
    } else {
      return {
        id: uuidv4(),
        success: false,
        content: [{ type: 'text', text: ` Failed to set the cell text: ${response.error}` }],
        error: response.error,
      };
    }
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Error setting the cell text: ${errMsg}` }],
      error: errMsg,
    };
  }
};

/**
 * get the text of a table cell
 * Read the content of a cell
 */
export const getPptTableCellDefinition: ToolDefinition = {
  name: 'wps_ppt_get_table_cell',
  description: ` Get the text of a cell in a PPT table.

Use for:
- "Read row 1, column 1 of the table"
- "Get the cell text"
- "Show the table data"`,
  category: ToolCategory.PRESENTATION,
  inputSchema: {
    type: 'object',
    properties: {
      slideIndex: {
        type: 'number',
        description: 'Slide number (starting from 1)',
      },
      tableIndex: {
        type: 'number',
        description: 'Table index (starting from 1)',
      },
      row: {
        type: 'number',
        description: 'Row number (starting from 1)',
      },
      col: {
        type: 'number',
        description: 'Column number (starting from 1)',
      },
    },
    required: ['slideIndex', 'tableIndex', 'row', 'col'],
  },
};

export const getPptTableCellHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { slideIndex, tableIndex, row, col } = args as {
    slideIndex: number;
    tableIndex: number;
    row: number;
    col: number;
  };

  try {
    const response = await wpsClient.executeMethod<{
      success: boolean;
      message: string;
      text: string;
    }>(
      'getPptTableCell',
      { slideIndex, tableIndex, row, col },
      WpsAppType.PRESENTATION
    );

    if (response.success && response.data) {
      return {
        id: uuidv4(),
        success: true,
        content: [
          {
            type: 'text',
            text: ` Cell content:\nSlide: ${slideIndex}\nTable: ${tableIndex}\nPosition: row ${row}, column ${col}\nContent: ${response.data.text}`,
          },
        ],
      };
    } else {
      return {
        id: uuidv4(),
        success: false,
        content: [{ type: 'text', text: ` Failed to get the cell content: ${response.error}` }],
        error: response.error,
      };
    }
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Error getting the cell content: ${errMsg}` }],
      error: errMsg,
    };
  }
};

/**
 * Set the overall table style
 * Supports borders, background, fonts and other table styles
 */
export const setPptTableStyleDefinition: ToolDefinition = {
  name: 'wps_ppt_set_table_style',
  description: ` Set the overall style of a PPT table.

Style properties (passed in the style object):
- borderColor: border colour (such as "#000000")
- borderWidth: border width (points)
- backgroundColor: background colour (such as "#FFFFFF")
- fontName: font name (such as "Microsoft YaHei")
- fontSize: font size (points)
- fontColor: font colour (such as "#333333")
- headerBackground: header row background
- alternateRowColor: alternate row colour

Use for:
- "Give the table a blue theme"
- "Change the table border and background"
- "Make the table look better"`,
  category: ToolCategory.PRESENTATION,
  inputSchema: {
    type: 'object',
    properties: {
      slideIndex: {
        type: 'number',
        description: 'Slide number (starting from 1)',
      },
      tableIndex: {
        type: 'number',
        description: 'Table index (starting from 1)',
      },
      style: {
        type: 'object',
        description: 'Style object with borderColor, borderWidth, backgroundColor, fontName, fontSize, fontColor, headerBackground, alternateRowColor and similar properties',
      },
    },
    required: ['slideIndex', 'tableIndex', 'style'],
  },
};

export const setPptTableStyleHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { slideIndex, tableIndex, style } = args as {
    slideIndex: number;
    tableIndex: number;
    style: Record<string, unknown>;
  };

  try {
    const response = await wpsClient.executeMethod<{
      success: boolean;
      message: string;
    }>(
      'setPptTableStyle',
      { slideIndex, tableIndex, style },
      WpsAppType.PRESENTATION
    );

    if (response.success) {
      const styleKeys = Object.keys(style).join(', ');
      return {
        id: uuidv4(),
        success: true,
        content: [
          {
            type: 'text',
            text: ` Table style set!\nSlide: ${slideIndex}\nTable: ${tableIndex}\nProperties set: ${styleKeys}`,
          },
        ],
      };
    } else {
      return {
        id: uuidv4(),
        success: false,
        content: [{ type: 'text', text: ` Failed to set the table style: ${response.error}` }],
        error: response.error,
      };
    }
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Error setting the table style: ${errMsg}` }],
      error: errMsg,
    };
  }
};

/**
 * Set the style of a table cell
 * Change the style of a cell (font, colour, background and more)
 */
export const setPptTableCellStyleDefinition: ToolDefinition = {
  name: 'wps_ppt_set_table_cell_style',
  description: ` Set the style of a cell in a PPT table.

Style properties (passed in the style object):
- backgroundColor: cell background colour
- fontName: Font name
- fontSize: font size (points)
- fontColor: Font colour
- bold: whether bold (boolean)
- italic: whether italic (boolean)
- alignment: text alignment (left/center/right)
- verticalAlignment: vertical alignment (top/middle/bottom)

Use for:
- "Make the background of row 1, column 1 blue"
- "Make the header cells bold"
- "Centre the cell text"`,
  category: ToolCategory.PRESENTATION,
  inputSchema: {
    type: 'object',
    properties: {
      slideIndex: {
        type: 'number',
        description: 'Slide number (starting from 1)',
      },
      tableIndex: {
        type: 'number',
        description: 'Table index (starting from 1)',
      },
      row: {
        type: 'number',
        description: 'Row number (starting from 1)',
      },
      col: {
        type: 'number',
        description: 'Column number (starting from 1)',
      },
      style: {
        type: 'object',
        description: 'Style object with backgroundColor, fontName, fontSize, fontColor, bold, italic, alignment, verticalAlignment and similar properties',
      },
    },
    required: ['slideIndex', 'tableIndex', 'row', 'col', 'style'],
  },
};

export const setPptTableCellStyleHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { slideIndex, tableIndex, row, col, style } = args as {
    slideIndex: number;
    tableIndex: number;
    row: number;
    col: number;
    style: Record<string, unknown>;
  };

  try {
    const response = await wpsClient.executeMethod<{
      success: boolean;
      message: string;
    }>(
      'setPptTableCellStyle',
      { slideIndex, tableIndex, row, col, style },
      WpsAppType.PRESENTATION
    );

    if (response.success) {
      const styleKeys = Object.keys(style).join(', ');
      return {
        id: uuidv4(),
        success: true,
        content: [
          {
            type: 'text',
            text: ` Cell style set!\nSlide: ${slideIndex}\nTable: ${tableIndex}\nPosition: row ${row}, column ${col}\nProperties set: ${styleKeys}`,
          },
        ],
      };
    } else {
      return {
        id: uuidv4(),
        success: false,
        content: [{ type: 'text', text: ` Failed to set the cell style: ${response.error}` }],
        error: response.error,
      };
    }
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Error setting the cell style: ${errMsg}` }],
      error: errMsg,
    };
  }
};

/**
 * Set the style of a table row
 * Change the style of a whole row
 */
export const setPptTableRowStyleDefinition: ToolDefinition = {
  name: 'wps_ppt_set_table_row_style',
  description: ` Set the style of a row in a PPT table.

Style properties (passed in the style object):
- backgroundColor: row background colour
- fontName: Font name
- fontSize: font size (points)
- fontColor: Font colour
- bold: whether bold (boolean)
- italic: whether italic (boolean)
- alignment: text alignment (left/center/right)
- height: row height (points)

Use for:
- "Give the header row a blue background and white text"
- "Make the first row bold"
- "Set the row height"`,
  category: ToolCategory.PRESENTATION,
  inputSchema: {
    type: 'object',
    properties: {
      slideIndex: {
        type: 'number',
        description: 'Slide number (starting from 1)',
      },
      tableIndex: {
        type: 'number',
        description: 'Table index (starting from 1)',
      },
      row: {
        type: 'number',
        description: 'Row number (starting from 1)',
      },
      style: {
        type: 'object',
        description: 'Style object with backgroundColor, fontName, fontSize, fontColor, bold, italic, alignment, height and similar properties',
      },
    },
    required: ['slideIndex', 'tableIndex', 'row', 'style'],
  },
};

export const setPptTableRowStyleHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { slideIndex, tableIndex, row, style } = args as {
    slideIndex: number;
    tableIndex: number;
    row: number;
    style: Record<string, unknown>;
  };

  try {
    const response = await wpsClient.executeMethod<{
      success: boolean;
      message: string;
    }>(
      'setPptTableRowStyle',
      { slideIndex, tableIndex, row, style },
      WpsAppType.PRESENTATION
    );

    if (response.success) {
      const styleKeys = Object.keys(style).join(', ');
      return {
        id: uuidv4(),
        success: true,
        content: [
          {
            type: 'text',
            text: ` Row style set!\nSlide: ${slideIndex}\nTable: ${tableIndex}\nRow: ${row}\nProperties set: ${styleKeys}`,
          },
        ],
      };
    } else {
      return {
        id: uuidv4(),
        success: false,
        content: [{ type: 'text', text: ` Failed to set the row style: ${response.error}` }],
        error: response.error,
      };
    }
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Error setting the row style: ${errMsg}` }],
      error: errMsg,
    };
  }
};

/**
 * Export all table Tools
 */
export const tableTools: RegisteredTool[] = [
  { definition: insertPptTableDefinition, handler: insertPptTableHandler },
  { definition: setPptTableCellDefinition, handler: setPptTableCellHandler },
  { definition: getPptTableCellDefinition, handler: getPptTableCellHandler },
  { definition: setPptTableStyleDefinition, handler: setPptTableStyleHandler },
  { definition: setPptTableCellStyleDefinition, handler: setPptTableCellStyleHandler },
  { definition: setPptTableRowStyleDefinition, handler: setPptTableRowStyleHandler },
];

export default tableTools;
