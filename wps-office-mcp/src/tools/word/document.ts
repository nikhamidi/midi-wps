/**
 * Input: document tool parameters
 * Output: document results
 * Pos: Word document tools. If you change this file, update this header and the README in its folder.
 * Word Document management Tools
 * Opens, switches and lists documents
 *
 * Contains:
 * - wps_word_get_open_documents: list all open documents
 * - wps_word_switch_document: switch to a document
 * - wps_word_open_document: open a document at a path
 * - wps_word_get_document_text: get the document text
 * - wps_word_insert_header: Set the header
 * - wps_word_insert_footer: Set the footer
 * - wps_word_generate_doc_toc: generate a table of contents automatically
 * - wps_word_insert_section_break: insert a section break
 * - wps_word_set_line_spacing: Set line spacing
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
 * list all open documents
 */
export const getOpenDocumentsDefinition: ToolDefinition = {
  name: 'wps_word_get_open_documents',
  description: ` List all open documents in WPS Writer.

Use for:
- "See which documents are open"
- "List all open Word files"
- "Show the document list"`,
  category: ToolCategory.DOCUMENT,
  inputSchema: {
    type: 'object',
    properties: {},
  },
};

export const getOpenDocumentsHandler: ToolHandler = async (
  _args: Record<string, unknown>
): Promise<ToolCallResult> => {
  try {
    const response = await wpsClient.executeMethod<{
      success: boolean;
      message: string;
      documents: Array<{ name: string; path: string; active: boolean }>;
    }>(
      'getOpenDocuments',
      {},
      WpsAppType.WRITER
    );

    if (response.success && response.data) {
      const docs = response.data.documents;
      if (!docs || docs.length === 0) {
        return {
          id: uuidv4(),
          success: true,
          content: [{ type: 'text', text: 'No documents are open' }],
        };
      }

      const docList = docs
        .map((doc, i) => `${i + 1}. ${doc.name}${doc.active ? ' ((active)' : ''}\n   Path: ${doc.path}`)
        .join('\n');

      return {
        id: uuidv4(),
        success: true,
        content: [
          {
            type: 'text',
            text: ` Open documents (${docs.length}):\n${docList}`,
          },
        ],
      };
    } else {
      return {
        id: uuidv4(),
        success: false,
        content: [{ type: 'text', text: ` Failed to list the documents: ${response.error}` }],
        error: response.error,
      };
    }
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Error listing the documents: ${errMsg}` }],
      error: errMsg,
    };
  }
};

/**
 * switch to a document
 */
export const switchDocumentDefinition: ToolDefinition = {
  name: 'wps_word_switch_document',
  description: ` Switch to a document by name.

Use for:
- "Switch to report.docx"
- "Open another document window"
- "Switch to the contract document"`,
  category: ToolCategory.DOCUMENT,
  inputSchema: {
    type: 'object',
    properties: {
      name: {
        type: 'string',
        description: 'Name of the document to switch to',
      },
    },
    required: ['name'],
  },
};

export const switchDocumentHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { name } = args as { name: string };

  if (!name || name.trim() === '') {
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: 'The document name cannot be empty!' }],
      error: 'Document name is empty',
    };
  }

  try {
    const response = await wpsClient.executeMethod<{
      success: boolean;
      message: string;
    }>(
      'switchDocument',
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
            text: ` Switched to document: ${name}`,
          },
        ],
      };
    } else {
      return {
        id: uuidv4(),
        success: false,
        content: [{ type: 'text', text: ` Failed to switch document: ${response.error}` }],
        error: response.error,
      };
    }
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Error switching document: ${errMsg}` }],
      error: errMsg,
    };
  }
};

/**
 * open a document at a path
 */
export const openDocumentDefinition: ToolDefinition = {
  name: 'wps_word_open_document',
  description: ` Open a Word document at a given path.

Use for:
- "Open the file on the desktop: report.docx"
- "Open the document at this path"
- "Load a Word file from a given location"`,
  category: ToolCategory.DOCUMENT,
  inputSchema: {
    type: 'object',
    properties: {
      filePath: {
        type: 'string',
        description: 'Path of the document to open',
      },
    },
    required: ['filePath'],
  },
};

export const openDocumentHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { filePath } = args as { filePath: string };

  if (!filePath || filePath.trim() === '') {
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: 'The file path cannot be empty!' }],
      error: 'File path is empty',
    };
  }

  try {
    const params = {
      filePath,
      path: filePath,
    };

    const response = await wpsClient.executeMethod<{
      success: boolean;
      message: string;
      documentName: string;
    }>(
      'openDocument',
      params,
      WpsAppType.WRITER
    );

    if (response.success && response.data) {
      return {
        id: uuidv4(),
        success: true,
        content: [
          {
            type: 'text',
            text: ` Document opened!\nFile: ${response.data.documentName || filePath}`,
          },
        ],
      };
    } else {
      return {
        id: uuidv4(),
        success: false,
        content: [{ type: 'text', text: ` Failed to open the document: ${response.error}` }],
        error: response.error,
      };
    }
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Error opening the document: ${errMsg}` }],
      error: errMsg,
    };
  }
};

/**
 * get the document text
 */
export const getDocumentTextDefinition: ToolDefinition = {
  name: 'wps_word_get_document_text',
  description: ` Get the text of the current Word document.

Use for:
- "Read the document"
- "Get the first 100 characters of the document"
- "Show characters 50 to 200 of the document"

A start and end position can be given to get part of the text. `,
  category: ToolCategory.DOCUMENT,
  inputSchema: {
    type: 'object',
    properties: {
      start: {
        type: 'number',
        description: 'Start position (character index), default the beginning',
      },
      end: {
        type: 'number',
        description: 'End position (character index), default the end of the document',
      },
    },
  },
};

export const getDocumentTextHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { start, end } = args as { start?: number; end?: number };

  try {
    const params: Record<string, unknown> = {};
    if (start !== undefined) params.start = start;
    if (end !== undefined) params.end = end;

    const response = await wpsClient.executeMethod<{
      success: boolean;
      message: string;
      text: string;
      length: number;
    }>(
      'getDocumentText',
      params,
      WpsAppType.WRITER
    );

    if (response.success && response.data) {
      const rangeInfo = start !== undefined || end !== undefined
        ? `\n Range: ${start ?? 0} - ${end ?? 'end'}`
        : '';

      return {
        id: uuidv4(),
        success: true,
        content: [
          {
            type: 'text',
            text: ` Document text (${response.data.length} characters)${rangeInfo}:\n\n${response.data.text}`,
          },
        ],
      };
    } else {
      return {
        id: uuidv4(),
        success: false,
        content: [{ type: 'text', text: ` Failed to get the document text: ${response.error}` }],
        error: response.error,
      };
    }
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Error getting the document text: ${errMsg}` }],
      error: errMsg,
    };
  }
};

/**
 * Set the header
 */
export const insertHeaderDefinition: ToolDefinition = {
  name: 'wps_word_insert_header',
  description: ` Set the header.

Use for:
- "Add a header to the document"
- "Set the header to the company name"
- "Change the header of section 2"`,
  category: ToolCategory.DOCUMENT,
  inputSchema: {
    type: 'object',
    properties: {
      text: {
        type: 'string',
        description: 'Header text',
      },
      section: {
        type: 'number',
        description: 'Section number (starting from 1), default 1',
        default: 1,
      },
    },
    required: ['text'],
  },
};

export const insertHeaderHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { text, section = 1 } = args as { text: string; section?: number };

  if (!text) {
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: 'The header text cannot be empty!' }],
      error: 'Header text is empty',
    };
  }

  try {
    const response = await wpsClient.executeMethod<{
      success: boolean;
      message: string;
    }>(
      'insertHeader',
      { text, section },
      WpsAppType.WRITER
    );

    if (response.success) {
      return {
        id: uuidv4(),
        success: true,
        content: [{ type: 'text', text: ` Header set: "${text}" (section ${section})` }],
      };
    } else {
      return {
        id: uuidv4(),
        success: false,
        content: [{ type: 'text', text: ` Failed to set the header: ${response.error}` }],
        error: response.error,
      };
    }
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Error setting the header: ${errMsg}` }],
      error: errMsg,
    };
  }
};

/**
 * Set the footer
 */
export const insertFooterDefinition: ToolDefinition = {
  name: 'wps_word_insert_footer',
  description: ` Set the footer.

Use for:
- "Add a footer to the document"
- "Set the footer to the page number"
- "Change the footer of section 1"`,
  category: ToolCategory.DOCUMENT,
  inputSchema: {
    type: 'object',
    properties: {
      text: {
        type: 'string',
        description: 'Footer text',
      },
      section: {
        type: 'number',
        description: 'Section number (starting from 1), default 1',
        default: 1,
      },
    },
    required: ['text'],
  },
};

export const insertFooterHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { text, section = 1 } = args as { text: string; section?: number };

  if (!text) {
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: 'The footer text cannot be empty!' }],
      error: 'Footer text is empty',
    };
  }

  try {
    const response = await wpsClient.executeMethod<{
      success: boolean;
      message: string;
    }>(
      'insertFooter',
      { text, section },
      WpsAppType.WRITER
    );

    if (response.success) {
      return {
        id: uuidv4(),
        success: true,
        content: [{ type: 'text', text: ` Footer set: "${text}" (section ${section})` }],
      };
    } else {
      return {
        id: uuidv4(),
        success: false,
        content: [{ type: 'text', text: ` Failed to set the footer: ${response.error}` }],
        error: response.error,
      };
    }
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Error setting the footer: ${errMsg}` }],
      error: errMsg,
    };
  }
};

/**
 * generate a table of contents automatically
 */
export const generateDocTocDefinition: ToolDefinition = {
  name: 'wps_word_generate_doc_toc',
  description: ` Generate a table of contents automatically from the heading styles in the document.

The headings in the document must use styles such as "Heading 1" and "Heading 2".

Use for:
- "Generate a table of contents for me"
- "Insert a table of contents at the start of the document"
- "generate a table of contents automatically"`,
  category: ToolCategory.DOCUMENT,
  inputSchema: {
    type: 'object',
    properties: {
      levels: {
        type: 'number',
        description: 'Number of heading levels to include, such as 3 for Heading 1-3, default 3',
        default: 3,
      },
    },
  },
};

export const generateDocTocHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { levels = 3 } = args as { levels?: number };

  try {
    const response = await wpsClient.executeMethod<{
      success: boolean;
      message: string;
    }>(
      'generateTOC',
      { levels },
      WpsAppType.WRITER
    );

    if (response.success) {
      return {
        id: uuidv4(),
        success: true,
        content: [{ type: 'text', text: ` Table of contents generated (heading levels 1-${levels}) ` }],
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
 * insert a section break
 */
export const insertSectionBreakDefinition: ToolDefinition = {
  name: 'wps_word_insert_section_break',
  description: ` Insert a section break to split the document into sections, so each can have its own page setup.

Use for:
- "Insert a section break"
- "Start a new section on the next page"
- "Break the section here"`,
  category: ToolCategory.DOCUMENT,
  inputSchema: {
    type: 'object',
    properties: {
      breakType: {
        type: 'string',
        description: 'Section break type: nextPage, continuous, evenPage, oddPage. Default nextPage',
        default: 'nextPage',
      },
    },
  },
};

export const insertSectionBreakHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { breakType = 'nextPage' } = args as { breakType?: string };

  try {
    const response = await wpsClient.executeMethod<{
      success: boolean;
      message: string;
    }>(
      'insertSectionBreak', // NOTE: macOS not implemented, Windows only
      { breakType },
      WpsAppType.WRITER
    );

    if (response.success) {
      return {
        id: uuidv4(),
        success: true,
        content: [{ type: 'text', text: ` Section break inserted (type: ${breakType}) ` }],
      };
    } else {
      return {
        id: uuidv4(),
        success: false,
        content: [{ type: 'text', text: ` Failed to insert the section break: ${response.error}` }],
        error: response.error,
      };
    }
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Error inserting the section break: ${errMsg}` }],
      error: errMsg,
    };
  }
};

/**
 * Set line spacing
 */
export const setLineSpacingDefinition: ToolDefinition = {
  name: 'wps_word_set_line_spacing',
  description: ` Set paragraph line spacing.

Use for:
- "Set the line spacing to 1.5"
- "Set the line spacing of paragraph 3 to double"
- "Adjust the line spacing"`,
  category: ToolCategory.DOCUMENT,
  inputSchema: {
    type: 'object',
    properties: {
      lineSpacing: {
        type: 'number',
        description: 'Line spacing (such as 1.0, 1.5, 2.0)',
      },
      paragraphIndex: {
        type: 'number',
        description: 'Paragraph index (starting from 0). Applies to the current paragraph or whole document if left out',
      },
    },
    required: ['lineSpacing'],
  },
};

export const setLineSpacingHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { lineSpacing, paragraphIndex } = args as { lineSpacing: number; paragraphIndex?: number };

  if (lineSpacing === undefined || lineSpacing <= 0) {
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: 'The line spacing must be a positive number!' }],
      error: 'Invalid line spacing',
    };
  }

  try {
    const params: Record<string, unknown> = { lineSpacing };
    if (paragraphIndex !== undefined) params.paragraphIndex = paragraphIndex;

    const response = await wpsClient.executeMethod<{
      success: boolean;
      message: string;
    }>(
      'setLineSpacing', // NOTE: macOS not implemented, Windows only
      params,
      WpsAppType.WRITER
    );

    if (response.success) {
      const target = paragraphIndex !== undefined ? ` paragraph ${paragraphIndex}` : 'current paragraph';
      return {
        id: uuidv4(),
        success: true,
        content: [{ type: 'text', text: ` Line spacing set to ${lineSpacing} (${target}) ` }],
      };
    } else {
      return {
        id: uuidv4(),
        success: false,
        content: [{ type: 'text', text: ` Failed to set the line spacing: ${response.error}` }],
        error: response.error,
      };
    }
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Error setting the line spacing: ${errMsg}` }],
      error: errMsg,
    };
  }
};

/**
 * Export all document Tools
 */
export const documentTools: RegisteredTool[] = [
  { definition: getOpenDocumentsDefinition, handler: getOpenDocumentsHandler },
  { definition: switchDocumentDefinition, handler: switchDocumentHandler },
  { definition: openDocumentDefinition, handler: openDocumentHandler },
  { definition: getDocumentTextDefinition, handler: getDocumentTextHandler },
  { definition: insertHeaderDefinition, handler: insertHeaderHandler },
  { definition: insertFooterDefinition, handler: insertFooterHandler },
  { definition: generateDocTocDefinition, handler: generateDocTocHandler },
  { definition: insertSectionBreakDefinition, handler: insertSectionBreakHandler },
  { definition: setLineSpacingDefinition, handler: setLineSpacingHandler },
];

export default documentTools;
