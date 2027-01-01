/**
 * Input: Word formatting parameters
 * Output: style and font results
 * Pos: Word formatting tools. If you change this file, update this header and the README in its folder.
 * Word formatting tools
 * Handles styles, fonts and tables of contents
 *
 * Contains:
 * - wps_word_apply_style: apply a style to the selection
 * - wps_word_set_font: set the font format
 * - wps_word_generate_toc: Generate a table of contents
 * - wps_word_insert_bookmark: insert a bookmark
 * - wps_word_set_page_setup: set the page layout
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
 * apply a style to the selection
 * Applies built-in Word styles such as Heading 1, Heading 2 and Normal
 */
export const applyStyleDefinition: ToolDefinition = {
  name: 'wps_word_apply_style',
  description: ` Apply a Word style to the current selection or a given range.

Common styles (use the names shown in WPS, which follow its display language):
- Heading 1, Heading 2, Heading 3...
- Normal, Body Text First Indent
- Quote, Emphasis
- List Paragraph

Use for:
- "Make this paragraph Heading 1"
- "Apply the Normal style"`,
  category: ToolCategory.DOCUMENT,
  inputSchema: {
    type: 'object',
    properties: {
      style_name: {
        type: 'string',
        description: 'Style name as shown in WPS, such as "Heading 1", "Normal", "Heading 1"',
      },
      range: {
        type: 'object',
        description: 'Range. Applies to the current selection if left out',
        properties: {
          start: {
            type: 'number',
            description: 'Start position (character index)',
          },
          end: {
            type: 'number',
            description: 'End position (character index)',
          },
        },
      },
    },
    required: ['style_name'],
  },
};

export const applyStyleHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { style_name, range } = args as {
    style_name: string;
    range?: { start: number; end: number };
  };

  try {
    const response = await wpsClient.executeMethod<{
      success: boolean;
      message: string;
      affectedText: string;
    }>(
      'applyStyle',
      { styleName: style_name, range },
      WpsAppType.WRITER
    );

    if (response.success && response.data) {
      return {
        id: uuidv4(),
        success: true,
        content: [
          {
            type: 'text',
            text: ` Style applied!\nStyle: ${style_name}\nText affected: ${response.data.affectedText}`,
          },
        ],
      };
    } else {
      return {
        id: uuidv4(),
        success: false,
        content: [{ type: 'text', text: ` Failed to apply the style: ${response.error}` }],
        error: response.error,
      };
    }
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

/**
 * set the font format
 */
export const setFontDefinition: ToolDefinition = {
  name: 'wps_word_set_font',
  description: ` Set font formatting, including font name, size, bold, italic and colour.

Use for:
- "Make the title Arial, size 24, bold"
- "Make this text red"
- "Change the whole document to Times New Roman, size 12"`,
  category: ToolCategory.DOCUMENT,
  inputSchema: {
    type: 'object',
    properties: {
      font_name: {
        type: 'string',
        description: 'Font name, such as "Times New Roman", "Calibri", "Arial"',
      },
      font_size: {
        type: 'number',
        description: 'Font size, such as 12, 14, 24',
      },
      bold: {
        type: 'boolean',
        description: 'Whether bold',
      },
      italic: {
        type: 'boolean',
        description: 'Whether italic',
      },
      underline: {
        type: 'boolean',
        description: 'Whether underlined',
      },
      color: {
        type: 'string',
        description: 'Font colour, as a name (red/blue/green) or hexadecimal (#FF0000)',
      },
      range: {
        type: 'string',
        description: 'Range: "selection" (current selection) or "all" (whole document). Default selection',
        enum: ['selection', 'all'],
      },
    },
    required: [],
  },
};

export const setFontHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { font_name, font_size, bold, italic, underline, color, range } = args as {
    font_name?: string;
    font_size?: number;
    bold?: boolean;
    italic?: boolean;
    underline?: boolean;
    color?: string;
    range?: string;
  };

  // At least one property is required
  if (!font_name && !font_size && bold === undefined && italic === undefined &&
      underline === undefined && !color) {
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: 'Specify at least one font property (such as font_name, font_size or bold)' }],
      error: 'No font properties specified',
    };
  }

  try {
    const response = await wpsClient.executeMethod<{
      success: boolean;
      message: string;
      settings: Record<string, unknown>;
    }>(
      'setFont',
      {
        fontName: font_name,
        fontSize: font_size,
        bold,
        italic,
        underline,
        color,
        range: range || 'selection',
      },
      WpsAppType.WRITER
    );

    if (response.success && response.data) {
      const settings = response.data.settings;
      let settingStr = '';
      if (settings.fontName) settingStr += ` Font: ${settings.fontName}\n`;
      if (settings.fontSize) settingStr += ` Font size: ${settings.fontSize}\n`;
      if (settings.bold !== undefined) settingStr += ` Bold: ${settings.bold ? 'yes' : 'no'}\n`;
      if (settings.italic !== undefined) settingStr += ` Italic: ${settings.italic ? 'yes' : 'no'}\n`;
      if (settings.color) settingStr += ` Colour: ${settings.color}\n`;

      return {
        id: uuidv4(),
        success: true,
        content: [
          {
            type: 'text',
            text: ` Font formatting set!\n${settingStr}`,
          },
        ],
      };
    } else {
      return {
        id: uuidv4(),
        success: false,
        content: [{ type: 'text', text: ` Failed to set the font: ${response.error}` }],
        error: response.error,
      };
    }
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Error setting the font: ${errMsg}` }],
      error: errMsg,
    };
  }
};

/**
 * Generate a table of contents
 * Generate a table of contents from the heading styles
 */
export const generateTocDefinition: ToolDefinition = {
  name: 'wps_word_generate_toc',
  description: ` Generate a table of contents from the heading styles in the document.

The headings in the document must use styles such as "Heading 1" and "Heading 2".

Use for:
- "Generate a table of contents for me"
- "Insert a table of contents at the start of the document"`,
  category: ToolCategory.DOCUMENT,
  inputSchema: {
    type: 'object',
    properties: {
      position: {
        type: 'string',
        description: 'Insert position: "start" (start of document) or "cursor" (cursor position). Default start',
        enum: ['start', 'cursor'],
      },
      levels: {
        type: 'number',
        description: 'Number of heading levels to include, such as 3 for Heading 1-3. Default 3',
      },
      include_page_numbers: {
        type: 'boolean',
        description: 'Whether to include page numbers, default true',
      },
    },
    required: [],
  },
};

export const generateTocHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { position, levels, include_page_numbers } = args as {
    position?: string;
    levels?: number;
    include_page_numbers?: boolean;
  };

  try {
    const response = await wpsClient.executeMethod<{
      success: boolean;
      message: string;
      levels: number;
    }>(
      'generateTOC',
      {
        position: position || 'start',
        levels: levels || 3,
        includePageNumbers: include_page_numbers !== false,
      },
      WpsAppType.WRITER
    );

    if (response.success && response.data) {
      return {
        id: uuidv4(),
        success: true,
        content: [
          {
            type: 'text',
            text: ` Table of contents generated!\nHeading levels: 1-${response.data.levels}\nPosition: ${position === 'cursor' ? 'cursor position' : 'start of document'}`,
          },
        ],
      };
    } else {
      return {
        id: uuidv4(),
        success: false,
        content: [{ type: 'text', text: ` Failed to generate the table of contents: ${response.error}` }],
        error: response.error,
      };
    }
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Error generating the table of contents: ${errMsg}` }],
      error: errMsg,
    };
  }
};

/**
 * insert a bookmark
 * Insert a bookmark at the cursor, for cross-references and navigation
 */
export const insertBookmarkDefinition: ToolDefinition = {
  name: 'wps_word_insert_bookmark',
  description: ` Insert a bookmark at the cursor or selection.

Bookmarks can be used for:
- Cross-references
- Hyperlink targets
- Quick navigation in the document

Use for:
- "Insert a bookmark here"
- "Mark this place as 'chapter_start'"`,
  category: ToolCategory.DOCUMENT,
  inputSchema: {
    type: 'object',
    properties: {
      name: {
        type: 'string',
        description: 'Bookmark name. No spaces, use letters and underscores',
      },
    },
    required: ['name'],
  },
};

export const insertBookmarkHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { name } = args as { name: string };

  try {
    const response = await wpsClient.executeMethod<{
      success: boolean;
      message: string;
    }>(
      'insertBookmark',
      { name },
      WpsAppType.WRITER
    );

    if (response.success) {
      return {
        id: uuidv4(),
        success: true,
        content: [
          {
            type: 'text',
            text: ` Bookmark inserted!\nBookmark name: ${name}`,
          },
        ],
      };
    } else {
      return {
        id: uuidv4(),
        success: false,
        content: [{ type: 'text', text: ` Failed to insert the bookmark: ${response.error}` }],
        error: response.error,
      };
    }
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Error inserting the bookmark: ${errMsg}` }],
      error: errMsg,
    };
  }
};

/**
 * set the page layout
 * Set the page orientation, margins and other page settings
 */
export const setPageSetupDefinition: ToolDefinition = {
  name: 'wps_word_set_page_setup',
  description: ` Set the page layout, including orientation and margins.

Use for:
- "Make the page landscape"
- "Set the top and bottom margins to 2 cm"
- "Make the page A4 landscape with margins of 2cm"`,
  category: ToolCategory.DOCUMENT,
  inputSchema: {
    type: 'object',
    properties: {
      orientation: {
        type: 'string',
        description: 'Page orientation: "portrait" (vertical) or "landscape" (horizontal)',
        enum: ['portrait', 'landscape'],
      },
      marginTop: {
        type: 'number',
        description: 'Top margin (points)',
      },
      marginBottom: {
        type: 'number',
        description: 'Bottom margin (points)',
      },
      marginLeft: {
        type: 'number',
        description: 'Left margin (points)',
      },
      marginRight: {
        type: 'number',
        description: 'Right margin (points)',
      },
    },
    required: [],
  },
};

export const setPageSetupHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { orientation, marginTop, marginBottom, marginLeft, marginRight } = args as {
    orientation?: string;
    marginTop?: number;
    marginBottom?: number;
    marginLeft?: number;
    marginRight?: number;
  };

  if (!orientation && marginTop === undefined && marginBottom === undefined &&
      marginLeft === undefined && marginRight === undefined) {
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: 'Specify at least one page setting (such as orientation or marginTop)' }],
      error: 'No page settings specified',
    };
  }

  try {
    const response = await wpsClient.executeMethod<{
      success: boolean;
      message: string;
      settings: Record<string, unknown>;
    }>(
      'setPageSetup',
      { orientation, marginTop, marginBottom, marginLeft, marginRight },
      WpsAppType.WRITER
    );

    if (response.success && response.data) {
      const s = response.data.settings;
      let desc = '';
      if (s.orientation) desc += ` Orientation: ${s.orientation === 'landscape' ? 'landscape' : 'portrait'}\n`;
      if (s.marginTop !== undefined) desc += ` Top margin: ${s.marginTop}pt\n`;
      if (s.marginBottom !== undefined) desc += ` Bottom margin: ${s.marginBottom}pt\n`;
      if (s.marginLeft !== undefined) desc += ` Left margin: ${s.marginLeft}pt\n`;
      if (s.marginRight !== undefined) desc += ` Right margin: ${s.marginRight}pt\n`;

      return {
        id: uuidv4(),
        success: true,
        content: [
          {
            type: 'text',
            text: ` Page layout set!\n${desc}`,
          },
        ],
      };
    } else {
      return {
        id: uuidv4(),
        success: false,
        content: [{ type: 'text', text: ` Failed to set the page layout: ${response.error}` }],
        error: response.error,
      };
    }
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Error setting the page layout: ${errMsg}` }],
      error: errMsg,
    };
  }
};

/**
 * Export all formatting Tools
 */
export const formatTools: RegisteredTool[] = [
  { definition: applyStyleDefinition, handler: applyStyleHandler },
  { definition: setFontDefinition, handler: setFontHandler },
  { definition: generateTocDefinition, handler: generateTocHandler },
  { definition: insertBookmarkDefinition, handler: insertBookmarkHandler },
  { definition: setPageSetupDefinition, handler: setPageSetupHandler },
];

export default formatTools;
