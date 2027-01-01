/**
 * Input: Word content parameters
 * Output: document content changes
 * Pos: Word content tools. If you change this file, update this header and the README in its folder.
 * Word content tools - document editing
 * Inserts text, finds and replaces, and handles tables, paragraph formats, headers and footers
 *
 * Contains:
 * - wps_word_insert_text: insert text in the document
 * - wps_word_find_replace: find and replace
 * - wps_word_insert_table: Insert a table
 * - wps_word_set_paragraph: set the paragraph format
 * - wps_word_insert_header: insert a header
 * - wps_word_insert_footer: insert a footer
 * - wps_word_get_active_document: Get the current document
 * - wps_word_insert_page_break: insert a page break
 * - wps_word_insert_comment: Insert a comment
 * - wps_word_set_font_style: Set the font style of the selected text
 * - wps_word_set_text_color: set the text colour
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
 * insert text in the document
 * Inserts text at the cursor, or the start or end of the document
 */
export const insertTextDefinition: ToolDefinition = {
  name: 'wps_word_insert_text',
  description: ` Insert text in a Word document.

Use for:
- "Add a title at the start of the document"
- "Insert this paragraph at the cursor"
- "Add a note at the end of the document"`,
  category: ToolCategory.DOCUMENT,
  inputSchema: {
    type: 'object',
    properties: {
      text: {
        type: 'string',
        description: 'Text to insert',
      },
      position: {
        type: 'string',
        description: 'Insert position: "cursor", "start" (start of document) or "end" (end of document). Default cursor',
        enum: ['cursor', 'start', 'end'],
      },
      style: {
        type: 'string',
        description: 'Style to apply after inserting, as named in WPS, such as "Heading 1" or "Normal"',
      },
      new_paragraph: {
        type: 'boolean',
        description: 'Whether to start a new paragraph after inserting, default false',
      },
    },
    required: ['text'],
  },
};

export const insertTextHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { text, position, style, new_paragraph } = args as {
    text: string;
    position?: string;
    style?: string;
    new_paragraph?: boolean;
  };

  if (!text || text.trim() === '') {
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: 'The text to insert cannot be empty!' }],
      error: 'Text is empty',
    };
  }

  try {
    // Handle line breaks when a new paragraph is needed
    const finalText = new_paragraph ? text + '\n' : text;

    const response = await wpsClient.executeMethod<{
      success: boolean;
      message: string;
      position: string;
      textLength: number;
    }>(
      'insertText',
      {
        text: finalText,
        position: position || 'cursor',
        style,
      },
      WpsAppType.WRITER
    );

    if (response.success && response.data) {
      const positionText =
        position === 'start' ? 'start of document' :
        position === 'end' ? 'end of document' : 'cursor position';

      return {
        id: uuidv4(),
        success: true,
        content: [
          {
            type: 'text',
            text: ` Text inserted!\nPosition: ${positionText}\nCharacters: ${response.data.textLength}${style ? `\nStyle: ${style}` : ''}`,
          },
        ],
      };
    } else {
      return {
        id: uuidv4(),
        success: false,
        content: [{ type: 'text', text: ` Failed to insert text: ${response.error}` }],
        error: response.error,
      };
    }
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Error inserting text: ${errMsg}` }],
      error: errMsg,
    };
  }
};

/**
 * find and replace
 * Finds and replaces text in the whole document
 */
export const findReplaceDefinition: ToolDefinition = {
  name: 'wps_word_find_replace',
  description: ` Find and replace text in a Word document.

Use for:
- "Replace every 'Company' with 'Group'"
- "Fix the typos in the document"
- "Replace a word everywhere"

Options:
- Match case
- Match whole words
- Replace everything or only one match `,
  category: ToolCategory.DOCUMENT,
  inputSchema: {
    type: 'object',
    properties: {
      find_text: {
        type: 'string',
        description: 'Text to find',
      },
      replace_text: {
        type: 'string',
        description: 'Replacement text. Leave out to only search',
      },
      replace_all: {
        type: 'boolean',
        description: 'Whether to replace everything, default true',
      },
      match_case: {
        type: 'boolean',
        description: 'Whether to match case, default false',
      },
      match_whole_word: {
        type: 'boolean',
        description: 'Whether to match whole words, default false',
      },
    },
    required: ['find_text'],
  },
};

export const findReplaceHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { find_text, replace_text, replace_all, match_case, match_whole_word } = args as {
    find_text: string;
    replace_text?: string;
    replace_all?: boolean;
    match_case?: boolean;
    match_whole_word?: boolean;
  };

  if (!find_text || find_text.trim() === '') {
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: 'The text to find cannot be empty!' }],
      error: 'Search text is empty',
    };
  }

  try {
    // Without replacement text, this is only a search
    const isReplaceMode = replace_text !== undefined && replace_text !== null;

    const response = await wpsClient.executeMethod<{
      success: boolean;
      message: string;
      findText: string;
      replaceText: string;
      count: number;
    }>(
      'findReplace',
      {
        findText: find_text,
        replaceText: isReplaceMode ? replace_text : '',
        replaceAll: replace_all !== false, // default true
        matchCase: match_case || false,
        matchWholeWord: match_whole_word || false,
        replaceMode: isReplaceMode,
      },
      WpsAppType.WRITER
    );

    if (response.success && response.data) {
      const result = response.data;

      if (isReplaceMode) {
        if (result.count === 0) {
          return {
            id: uuidv4(),
            success: true,
            content: [
              {
                type: 'text',
                text: `"${find_text}" was not found, nothing was replaced `,
              },
            ],
          };
        }
        return {
          id: uuidv4(),
          success: true,
          content: [
            {
              type: 'text',
              text: ` Replaced!\nFind: "${find_text}"\nReplace with: "${replace_text}"\nReplacements: ${result.count}`,
            },
          ],
        };
      } else {
        return {
          id: uuidv4(),
          success: true,
          content: [
            {
              type: 'text',
              text: ` Search done!\n"${find_text}" appears ${result.count} times in the document `,
            },
          ],
        };
      }
    } else {
      return {
        id: uuidv4(),
        success: false,
        content: [{ type: 'text', text: ` Find and replace failed: ${response.error}` }],
        error: response.error,
      };
    }
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Find and replace error: ${errMsg}` }],
      error: errMsg,
    };
  }
};

/**
 * Insert a table at the cursor
 */
export const insertTableDefinition: ToolDefinition = {
  name: 'wps_word_insert_table',
  description: 'Insert a table at the cursor',
  category: ToolCategory.DOCUMENT,
  inputSchema: {
    type: 'object',
    properties: {
      rows: { type: 'number', description: 'Number of rows' },
      cols: { type: 'number', description: 'Number of columns' },
    },
    required: ['rows', 'cols'],
  },
};

export const insertTableHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { rows, cols } = args as { rows: number; cols: number };
  try {
    const response = await wpsClient.executeMethod<{ success: boolean; message: string }>(
      'insertTable',
      { rows, cols },
      WpsAppType.WRITER
    );
    if (response.success) {
      return {
        id: uuidv4(),
        success: true,
        content: [{ type: 'text', text: ` Inserted a ${rows}×${cols} table ` }],
      };
    }
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Failed to insert the table: ${response.error}` }],
      error: response.error,
    };
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return { id: uuidv4(), success: false, content: [{ type: 'text', text: ` Error inserting the table: ${errMsg}` }], error: errMsg };
  }
};

/**
 * Set the format of the current paragraph
 */
export const setParagraphDefinition: ToolDefinition = {
  name: 'wps_word_set_paragraph',
  description: 'Set the current paragraph format (alignment, line spacing and more)',
  category: ToolCategory.DOCUMENT,
  inputSchema: {
    type: 'object',
    properties: {
      alignment: { type: 'string', description: 'Alignment: left/center/right/justify' },
      lineSpacing: { type: 'number', description: 'Line spacing multiple, such as 1.5, 2' },
    },
  },
};

export const setParagraphHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const params = args as { alignment?: string; lineSpacing?: number };
  try {
    const response = await wpsClient.executeMethod<{ success: boolean; message: string }>(
      'setParagraph',
      params,
      WpsAppType.WRITER
    );
    if (response.success) {
      return {
        id: uuidv4(),
        success: true,
        content: [{ type: 'text', text: 'Paragraph format set' }],
      };
    }
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Failed to set the paragraph: ${response.error}` }],
      error: response.error,
    };
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return { id: uuidv4(), success: false, content: [{ type: 'text', text: ` Error setting the paragraph: ${errMsg}` }], error: errMsg };
  }
};

/**
 * Get the active document
 */
export const getActiveDocumentDefinition: ToolDefinition = {
  name: 'wps_word_get_active_document',
  description: 'Get basic information about the active WPS Writer document',
  category: ToolCategory.DOCUMENT,
  inputSchema: {
    type: 'object',
    properties: {},
  },
};

export const getActiveDocumentHandler: ToolHandler = async (
  _args: Record<string, unknown>
): Promise<ToolCallResult> => {
  try {
    const response = await wpsClient.executeMethod<{
      success: boolean;
      name: string;
      path: string;
      pageCount: number;
      wordCount: number;
    }>(
      'getActiveDocument',
      {},
      WpsAppType.WRITER
    );
    if (response.success && response.data) {
      const d = response.data;
      return {
        id: uuidv4(),
        success: true,
        content: [{ type: 'text', text: ` Current document: ${d.name}\nPath: ${d.path}\nPages: ${d.pageCount}\nWords: ${d.wordCount}` }],
      };
    }
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Failed to get the document information: ${response.error}` }],
      error: response.error,
    };
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return { id: uuidv4(), success: false, content: [{ type: 'text', text: ` Error getting the document information: ${errMsg}` }], error: errMsg };
  }
};

/**
 * Insert an image in the document
 */
export const insertImageDefinition: ToolDefinition = {
  name: 'wps_word_insert_image',
  description: ` Insert an image in a Word document.

Use for:
- "Insert an image in the document"
- "Put this screenshot in the document"
- "Insert a logo at the cursor: logo"`,
  category: ToolCategory.DOCUMENT,
  inputSchema: {
    type: 'object',
    properties: {
      imagePath: {
        type: 'string',
        description: 'Image file path',
      },
      width: {
        type: 'number',
        description: 'Image width (points), optional',
      },
      height: {
        type: 'number',
        description: 'Image height (points), optional',
      },
    },
    required: ['imagePath'],
  },
};

export const insertImageHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { imagePath, width, height } = args as {
    imagePath: string;
    width?: number;
    height?: number;
  };

  if (!imagePath || imagePath.trim() === '') {
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: 'The image path cannot be empty!' }],
      error: 'Image path is empty',
    };
  }

  try {
    // Cross-platform parameters: both macOS and Windows read params.path first, imagePath and filePath are kept as aliases
    const response = await wpsClient.executeMethod<{
      success: boolean;
      message: string;
    }>(
      'insertImage',
      { imagePath, path: imagePath, filePath: imagePath, width, height },
      WpsAppType.WRITER
    );

    if (response.success) {
      return {
        id: uuidv4(),
        success: true,
        content: [
          {
            type: 'text',
            text: ` Image inserted!\nPath: ${imagePath}${width ? `\nWidth: ${width} pt` : ''}${height ? `\nHeight: ${height} pt ` : ''}`,
          },
        ],
      };
    }
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Failed to insert the image: ${response.error}` }],
      error: response.error,
    };
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Error inserting the image: ${errMsg}` }],
      error: errMsg,
    };
  }
};

/**
 * Export all content Tools
 */
export const insertPageBreakDefinition: ToolDefinition = {
  name: 'wps_word_insert_page_break',
  description: 'Insert a page break at the cursor',
  category: ToolCategory.DOCUMENT,
  inputSchema: {
    type: 'object',
    properties: {},
    required: [],
  },
};

export const insertPageBreakHandler: ToolHandler = async (
  _args: Record<string, unknown>
): Promise<ToolCallResult> => {
  try {
    const response = await wpsClient.executeMethod<{ success: boolean; message: string }>(
      'insertPageBreak',
      {},
      WpsAppType.WRITER
    );
    return {
      id: uuidv4(),
      success: response.success,
      content: [{ type: 'text', text: response.success ? 'Page break inserted' : (response.data as any)?.message || 'Insert failed' }],
    };
  } catch (e: any) {
    return { id: uuidv4(), success: false, content: [{ type: 'text', text: ` Error inserting the page break: ${e.message}` }], error: e.message };
  }
};

export const setFontStyleDefinition: ToolDefinition = {
  name: 'wps_word_set_font_style',
  description: 'Set the font style of the selected text',
  category: ToolCategory.DOCUMENT,
  inputSchema: {
    type: 'object',
    properties: {
      fontName: { type: 'string', description: 'Font name' },
      fontSize: { type: 'number', description: 'Font size' },
      bold: { type: 'boolean', description: 'Whether bold' },
      italic: { type: 'boolean', description: 'Whether italic' },
    },
    required: [],
  },
};

export const setFontStyleHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  try {
    const response = await wpsClient.executeMethod<{ success: boolean; message: string }>(
      'setFont',
      args,
      WpsAppType.WRITER
    );
    return {
      id: uuidv4(),
      success: response.success,
      content: [{ type: 'text', text: response.success ? 'Font set' : (response.data as any)?.message || 'Setting failed' }],
    };
  } catch (e: any) {
    return { id: uuidv4(), success: false, content: [{ type: 'text', text: ` Error setting the font: ${e.message}` }], error: e.message };
  }
};

/**
 * Insert a comment on the selection
 */
export const insertCommentDefinition: ToolDefinition = {
  name: 'wps_word_insert_comment',
  description: 'Insert a comment on the selection',
  category: ToolCategory.DOCUMENT,
  inputSchema: {
    type: 'object',
    properties: {
      text: { type: 'string', description: 'Comment text' },
    },
    required: ['text'],
  },
};

export const insertCommentHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { text } = args as { text: string };
  if (!text || text.trim() === '') {
    return { id: uuidv4(), success: false, content: [{ type: 'text', text: 'The comment cannot be empty!' }], error: 'Comment is empty' };
  }
  try {
    const response = await wpsClient.executeMethod<{ success: boolean; message: string }>(
      'addComment',
      { text },
      WpsAppType.WRITER
    );
    return {
      id: uuidv4(),
      success: response.success,
      content: [{ type: 'text', text: response.success ? 'Comment inserted' : (response.data as any)?.message || 'Insert failed' }],
    };
  } catch (e: any) {
    return { id: uuidv4(), success: false, content: [{ type: 'text', text: ` Error inserting the comment: ${e.message}` }], error: e.message };
  }
};

/**
 * Set the colour of the selected text
 */
export const setTextColorDefinition: ToolDefinition = {
  name: 'wps_word_set_text_color',
  description: 'Set the colour of the selected text',
  category: ToolCategory.DOCUMENT,
  inputSchema: {
    type: 'object',
    properties: {
      color: { type: 'string', description: 'Colour, such as "#FF0000", "red"' },
    },
    required: ['color'],
  },
};

export const setTextColorHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { color } = args as { color: string };
  if (!color || color.trim() === '') {
    return { id: uuidv4(), success: false, content: [{ type: 'text', text: 'The colour cannot be empty!' }], error: 'Colour is empty' };
  }
  try {
    const response = await wpsClient.executeMethod<{ success: boolean; message: string }>(
      'setTextColor', // NOTE: macOS not implemented, Windows only
      { color },
      WpsAppType.WRITER
    );
    return {
      id: uuidv4(),
      success: response.success,
      content: [{ type: 'text', text: response.success ? ` Text colour set to ${color}` : (response.data as any)?.message || 'Setting failed' }],
    };
  } catch (e: any) {
    return { id: uuidv4(), success: false, content: [{ type: 'text', text: ` Error setting the text colour: ${e.message}` }], error: e.message };
  }
};

/**
 * Get the paragraph structure of the document
 * Returns the text, style and position of paragraphs, to understand the document and find where to fill in
 */
export const getParagraphsDefinition: ToolDefinition = {
  name: 'wps_word_get_paragraphs',
  description: ` Get the paragraph structure of a Word document: the text, style and character position of each paragraph.

Use for:
- "Understand the structure of the document"
- "Show the paragraphs in the document"
- "Show me which parts of the template need filling in"
- Read the document structure before filling in a template, to find the places to fill

Returns the paragraph index, text, style name and start and end character positions.
Supports paging (startParagraph/endParagraph). Returns the first 50 paragraphs by default. `,
  category: ToolCategory.DOCUMENT,
  inputSchema: {
    type: 'object',
    properties: {
      start_paragraph: { type: 'number', description: 'First paragraph index (starting from 1), default 1' },
      end_paragraph: { type: 'number', description: 'Last paragraph index, default is the first +49' },
    },
    required: [],
  },
};

export const getParagraphsHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { start_paragraph, end_paragraph } = args as {
    start_paragraph?: number;
    end_paragraph?: number;
  };
  try {
    const execParams: Record<string, unknown> = {};
    if (start_paragraph != null) execParams.startParagraph = start_paragraph;
    if (end_paragraph != null) execParams.endParagraph = end_paragraph;
    const response = await wpsClient.executeMethod<{
      paragraphs: Array<{ index: number; text: string; style: string; start: number; end: number }>;
      totalCount: number;
      returnedCount: number;
    }>('getDocumentParagraphs', execParams, WpsAppType.WRITER);

    if (response.success && response.data) {
      const { paragraphs, totalCount, returnedCount } = response.data;
      const lines = paragraphs.map(
        (p) => `[${p.index}] (${p.style}) ${p.text}`
      );
      return {
        id: uuidv4(),
        success: true,
        content: [{ type: 'text', text: ` Paragraph structure (${totalCount} in total, ${returnedCount} returned):\n${lines.join('\n')}` }],
      };
    }
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Failed to get the paragraph structure: ${response.error}` }],
      error: response.error,
    };
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Error getting the paragraph structure: ${errMsg}` }],
      error: errMsg,
    };
  }
};

/**
 * Find text and return positions (no replacing)
 * Returns the position and context of matches, for exact operations later
 */
export const findInDocumentDefinition: ToolDefinition = {
  name: 'wps_word_find_in_document',
  description: ` Find text in a Word document and return its positions without replacing anything.

Use for:
- "Find where 'Project name' is in the document"
- "See which parts of the document need filling in"
- Locate a keyword with this tool before using smart_fill_field

Returns the matched text, start and end character positions, paragraph index and context (50 characters either side).
Unlike find_replace, this only searches. It returns positions for later operations. `,
  category: ToolCategory.DOCUMENT,
  inputSchema: {
    type: 'object',
    properties: {
      find_text: { type: 'string', description: 'Text to find' },
      match_case: { type: 'boolean', description: 'Whether to match case, default false' },
      match_whole_word: { type: 'boolean', description: 'Whether to match whole words, default false' },
      max_results: { type: 'number', description: 'Maximum number of results, default 20' },
    },
    required: ['find_text'],
  },
};

export const findInDocumentHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { find_text, match_case, match_whole_word, max_results } = args as {
    find_text: string;
    match_case?: boolean;
    match_whole_word?: boolean;
    max_results?: number;
  };
  if (!find_text || find_text.trim() === '') {
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: 'The text to find cannot be empty!' }],
      error: 'Search text is empty',
    };
  }
  try {
    const response = await wpsClient.executeMethod<{
      results: Array<{ text: string; start: number; end: number; paragraphIndex: number; context: string }>;
      count: number;
      findText: string;
    }>(
      'findInDocument',
      {
        findText: find_text,
        matchCase: match_case || false,
        matchWholeWord: match_whole_word || false,
        maxResults: max_results || 20,
      },
      WpsAppType.WRITER
    );

    if (response.success && response.data) {
      const { results, count, findText } = response.data;
      if (count === 0) {
        return { id: uuidv4(), success: true, content: [{ type: 'text', text: ` Not found: "${findText}"` }] };
      }
      const lines = results.map((r) => `  Paragraph ${r.paragraphIndex} [${r.start}-${r.end}]: ...${r.context}...`);
      return {
        id: uuidv4(),
        success: true,
        content: [{ type: 'text', text: ` Found "${findText}" ${count} times:\n${lines.join('\n')}` }],
      };
    }
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Search failed: ${response.error}` }],
      error: response.error,
    };
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Search error: ${errMsg}` }],
      error: errMsg,
    };
  }
};

/**
 * Fill in template fields intelligently
 * Detects the fill pattern near a keyword (underline, after colon, after label, placeholder), inserts the content in the right place and keeps the formatting
 */
export const smartFillFieldDefinition: ToolDefinition = {
  name: 'wps_word_smart_fill_field',
  description: ` Fill in fields in a Word template intelligently. Detects the fill pattern near a keyword, inserts the content in the right place and keeps the original formatting.

Use for:
- "Fill in the project name as 'XX system project'"
- "Fill in the client as 'XX Company'"
- "Fill in the project number in the template: '2026-001'"
- Any case where a template needs "filling in" rather than "replacing"

Supported fill modes (fill_mode, default auto):
- auto: detect automatically (recommended)
- underline: the keyword is followed by an underline ___, which is replaced with the content
- afterColon: the keyword is followed by a colon (full-width or :), and the content goes after it
- afterLabel: the keyword is a label, and the content goes directly after it
- placeholder: the keyword is inside {} or full-width brackets, and the whole placeholder is replaced

Important: to fill in templates, use this tool rather than find_replace, which deletes the keyword itself and may break the formatting. `,
  category: ToolCategory.DOCUMENT,
  inputSchema: {
    type: 'object',
    properties: {
      keyword: { type: 'string', description: 'Keyword to fill in (such as "Project name" or "Client")' },
      value: { type: 'string', description: 'Value to fill in (such as "XX system project")' },
      fill_mode: {
        type: 'string',
        description: 'Fill mode: auto, underline, afterColon, afterLabel, placeholder. Default auto',
        enum: ['auto', 'underline', 'afterColon', 'afterLabel', 'placeholder'],
      },
    },
    required: ['keyword', 'value'],
  },
};

export const smartFillFieldHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { keyword, value, fill_mode } = args as { keyword: string; value: string; fill_mode?: string };
  if (!keyword || keyword.trim() === '') {
    return { id: uuidv4(), success: false, content: [{ type: 'text', text: 'The keyword cannot be empty!' }], error: 'Keyword is empty' };
  }
  if (value == null) {
    return { id: uuidv4(), success: false, content: [{ type: 'text', text: 'The value cannot be missing (an empty string clears the field)' }], error: 'Value is missing' };
  }
  try {
    const response = await wpsClient.executeMethod<{
      keyword: string; value: string; fillMode: string; result: string;
    }>(
      'smartFillField',
      { keyword, value, fillMode: fill_mode || 'auto' },
      WpsAppType.WRITER
    );
    if (response.success && response.data) {
      const { fillMode, result } = response.data;
      return {
        id: uuidv4(),
        success: true,
        content: [{ type: 'text', text: ` Filled in!\nKeyword: "${keyword}"\nValue: "${value}"\nFill mode: ${fillMode}\nResult: ${result}` }],
      };
    }
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Fill failed: ${response.error}` }],
      error: response.error,
    };
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Fill error: ${errMsg}` }],
      error: errMsg,
    };
  }
};

/**
 * Replace bookmark content
 * Finds a bookmark by name and replaces its content, keeping the position and formatting
 */
export const replaceBookmarkContentDefinition: ToolDefinition = {
  name: 'wps_word_replace_bookmark_content',
  description: ` Replace the content of a bookmark in a Word document. Finds the bookmark by name, replaces its text and keeps the original formatting.

Use for:
- "Change the content of bookmark 'project_name' to 'XX project'"
- When a template marks the places to fill with bookmarks

Note: the bookmark is recreated automatically after replacing, so it is not lost. `,
  category: ToolCategory.DOCUMENT,
  inputSchema: {
    type: 'object',
    properties: {
      name: { type: 'string', description: 'Bookmark name' },
      text: { type: 'string', description: 'New text' },
    },
    required: ['name', 'text'],
  },
};

export const replaceBookmarkContentHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { name, text } = args as { name: string; text: string };
  if (!name || name.trim() === '') {
    return { id: uuidv4(), success: false, content: [{ type: 'text', text: 'The bookmark name cannot be empty!' }], error: 'Bookmark name is empty' };
  }
  if (text == null) {
    return { id: uuidv4(), success: false, content: [{ type: 'text', text: 'The replacement text cannot be missing (an empty string clears the bookmark)' }], error: 'Replacement text is missing' };
  }
  try {
    const response = await wpsClient.executeMethod<{
      name: string; text: string; start: number; end: number;
    }>('replaceBookmarkContent', { name, text }, WpsAppType.WRITER);
    if (response.success && response.data) {
      return {
        id: uuidv4(),
        success: true,
        content: [{ type: 'text', text: ` Bookmark content replaced!\nBookmark: "${name}"\nNew content: "${text}"` }],
      };
    }
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Failed to replace the bookmark content: ${response.error}` }],
      error: response.error,
    };
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Error replacing the bookmark content: ${errMsg}` }],
      error: errMsg,
    };
  }
};

export const contentTools: RegisteredTool[] = [
  { definition: insertTextDefinition, handler: insertTextHandler },
  { definition: findReplaceDefinition, handler: findReplaceHandler },
  { definition: insertTableDefinition, handler: insertTableHandler },
  { definition: setParagraphDefinition, handler: setParagraphHandler },
  { definition: getActiveDocumentDefinition, handler: getActiveDocumentHandler },
  { definition: insertImageDefinition, handler: insertImageHandler },
  { definition: insertPageBreakDefinition, handler: insertPageBreakHandler },
  { definition: setFontStyleDefinition, handler: setFontStyleHandler },
  { definition: insertCommentDefinition, handler: insertCommentHandler },
  { definition: setTextColorDefinition, handler: setTextColorHandler },
  { definition: getParagraphsDefinition, handler: getParagraphsHandler },
  { definition: findInDocumentDefinition, handler: findInDocumentHandler },
  { definition: smartFillFieldDefinition, handler: smartFillFieldHandler },
  { definition: replaceBookmarkContentDefinition, handler: replaceBookmarkContentHandler },
];

export default contentTools;
