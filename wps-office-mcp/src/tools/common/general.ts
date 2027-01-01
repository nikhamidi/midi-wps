/**
 * Input: general operation tool parameters
 * Output: operation result
 * Pos: general operation tools. If you change this file, update this header and the README in its folder.
 * General tools - save, connection check, text selection and other basics
 *
 * Contains:
 * - wps_common_save: Save the current document
 * - wps_common_save_as: save as
 * - wps_common_ping: check the WPS connection
 * - wps_common_wire_check: check the communication line
 * - wps_common_get_app_info: get WPS app information
 * - wps_common_get_selected_text: get the selected text
 * - wps_common_set_selected_text: replace the selected text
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

// ============================================================
// 1. wps_common_save - Save the current document
// ============================================================

export const saveDefinition: ToolDefinition = {
  name: 'wps_common_save',
  description: ` Save the current document.

Use for:
- "Save this"
- "Ctrl+S"
- "Save my changes"

Features:
- Saves the active document
- If the document was never saved, WPS may ask for a save path `,
  category: ToolCategory.COMMON,
  inputSchema: {
    type: 'object',
    properties: {},
    required: [],
  },
};

export const saveHandler: ToolHandler = async (
  _args: Record<string, unknown>
): Promise<ToolCallResult> => {
  try {
    const response = await wpsClient.executeMethod<{
      success: boolean;
      message: string;
    }>('save', {});

    if (response.success) {
      return {
        id: uuidv4(),
        success: true,
        content: [
          { type: 'text', text: ` Document saved!${response.data?.message || ''}` },
        ],
      };
    } else {
      return {
        id: uuidv4(),
        success: false,
        content: [{ type: 'text', text: ` Save failed: ${response.error}` }],
        error: response.error,
      };
    }
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Save error: ${errMsg}` }],
      error: errMsg,
    };
  }
};

// ============================================================
// 2. wps_common_save_as - save as
// ============================================================

export const saveAsDefinition: ToolDefinition = {
  name: 'wps_common_save_as',
  description: ` Save the current document to a given path and format.

Use for:
- "Save as, to the desktop"
- "Save under another name"
- "Save a copy to a given location"

Features:
- Accepts a full file path
- Save format is optional `,
  category: ToolCategory.COMMON,
  inputSchema: {
    type: 'object',
    properties: {
      filePath: {
        type: 'string',
        description: 'Full path of the target file, including file name and extension',
      },
      format: {
        type: 'string',
        description: 'Save format (optional), such as docx, xlsx, pptx',
      },
    },
    required: ['filePath'],
  },
};

export const saveAsHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { filePath, format } = args as {
    filePath: string;
    format?: string;
  };

  if (!filePath || filePath.trim() === '') {
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: 'The file path cannot be empty. Specify a save path' }],
      error: 'File path is empty',
    };
  }

  try {
    const params: Record<string, unknown> = {
      filePath,
      path: filePath,
      outputPath: filePath,
    };
    if (format) {
      params.format = format.toLowerCase().replace(/^\./, '');
    }

    const response = await wpsClient.executeMethod<{
      success: boolean;
      message: string;
      outputPath: string;
    }>('saveAs', params);

    if (response.success && response.data) {
      return {
        id: uuidv4(),
        success: true,
        content: [
          {
            type: 'text',
            text: ` Saved as a new file!\nOutput path: ${response.data.outputPath || filePath}`,
          },
        ],
      };
    } else {
      return {
        id: uuidv4(),
        success: false,
        content: [{ type: 'text', text: ` Save as failed: ${response.error}` }],
        error: response.error,
      };
    }
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Save as error: ${errMsg}` }],
      error: errMsg,
    };
  }
};

// ============================================================
// 3. wps_common_ping - check the WPS connection
// ============================================================

export const pingDefinition: ToolDefinition = {
  name: 'wps_common_ping',
  description: ` Check the connection to the WPS app.

Use for:
- "WPS connected?"
- "Check whether WPS is online"
- "Test the WPS connection"

Features:
- Quickly checks whether the WPS add-in can be reached
- Returns the connection status `,
  category: ToolCategory.COMMON,
  inputSchema: {
    type: 'object',
    properties: {},
    required: [],
  },
};

export const pingHandler: ToolHandler = async (
  _args: Record<string, unknown>
): Promise<ToolCallResult> => {
  try {
    const response = await wpsClient.executeMethod<{
      success: boolean;
      message: string;
    }>('ping', {});

    if (response.success) {
      return {
        id: uuidv4(),
        success: true,
        content: [
          { type: 'text', text: `WPS connection OK!${response.data?.message || 'pong'}` },
        ],
      };
    } else {
      return {
        id: uuidv4(),
        success: false,
        content: [{ type: 'text', text: `WPS connection failed: ${response.error}` }],
        error: response.error,
      };
    }
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: `WPS connection check error: ${errMsg}` }],
      error: errMsg,
    };
  }
};

// ============================================================
// 4. wps_common_wire_check - check the communication line
// ============================================================

export const wireCheckDefinition: ToolDefinition = {
  name: 'wps_common_wire_check',
  description: ` Check the communication line to the WPS add-in.

Use for:
- "Check the communication status"
- "Diagnose a connection problem"
- "Is the communication line working?"

Features:
- A more detailed check than ping
- Returns latency, protocol status and more `,
  category: ToolCategory.COMMON,
  inputSchema: {
    type: 'object',
    properties: {},
    required: [],
  },
};

export const wireCheckHandler: ToolHandler = async (
  _args: Record<string, unknown>
): Promise<ToolCallResult> => {
  try {
    const response = await wpsClient.executeMethod<{
      success: boolean;
      message: string;
      latency?: number;
      protocol?: string;
    }>('wireCheck', {});

    if (response.success && response.data) {
      const data = response.data;
      let info = 'Communication line OK!';
      if (data.latency !== undefined) {
        info += `\n Latency: ${data.latency}ms`;
      }
      if (data.protocol) {
        info += `\n Protocol: ${data.protocol}`;
      }
      if (data.message) {
        info += `\n${data.message}`;
      }

      return {
        id: uuidv4(),
        success: true,
        content: [{ type: 'text', text: info }],
      };
    } else {
      return {
        id: uuidv4(),
        success: false,
        content: [{ type: 'text', text: ` Communication check failed: ${response.error}` }],
        error: response.error,
      };
    }
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Communication check error: ${errMsg}` }],
      error: errMsg,
    };
  }
};

// ============================================================
// 5. wps_common_get_app_info - get WPS app information
// ============================================================

export const getAppInfoDefinition: ToolDefinition = {
  name: 'wps_common_get_app_info',
  description: ` Get basic information about the WPS app.

Use for:
- "WPS version?"
- "Show WPS information"
- "Get the app status"

Features:
- Returns the WPS version and build
- Returns the open document
- Returns the platform `,
  category: ToolCategory.COMMON,
  inputSchema: {
    type: 'object',
    properties: {},
    required: [],
  },
};

export const getAppInfoHandler: ToolHandler = async (
  _args: Record<string, unknown>
): Promise<ToolCallResult> => {
  try {
    const response = await wpsClient.executeMethod<{
      success: boolean;
      message: string;
      version?: string;
      build?: string;
      platform?: string;
      activeDocument?: string;
    }>('getAppInfo', {});

    if (response.success && response.data) {
      const data = response.data;
      const lines: string[] = ['WPS app information:'];
      if (data.version) lines.push(` version: ${data.version}`);
      if (data.build) lines.push(` Build: ${data.build}`);
      if (data.platform) lines.push(` Platform: ${data.platform}`);
      if (data.activeDocument) lines.push(` Current document: ${data.activeDocument}`);
      if (data.message) lines.push(data.message);

      return {
        id: uuidv4(),
        success: true,
        content: [{ type: 'text', text: lines.join('\n') }],
      };
    } else {
      return {
        id: uuidv4(),
        success: false,
        content: [{ type: 'text', text: ` Failed to get app information: ${response.error}` }],
        error: response.error,
      };
    }
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Error getting app information: ${errMsg}` }],
      error: errMsg,
    };
  }
};

// ============================================================
// 6. wps_common_get_selected_text - get the selected text
// ============================================================

export const getSelectedTextDefinition: ToolDefinition = {
  name: 'wps_common_get_selected_text',
  description: ` Get the selected text in the current document.

Use for:
- "Read what I selected"
- "Get the text of the current selection"
- "See what I selected"

Features:
- Returns the selection as plain text
- Works with Word, Excel and PPT`,
  category: ToolCategory.COMMON,
  inputSchema: {
    type: 'object',
    properties: {},
    required: [],
  },
};

export const getSelectedTextHandler: ToolHandler = async (
  _args: Record<string, unknown>
): Promise<ToolCallResult> => {
  try {
    const response = await wpsClient.executeMethod<{
      success: boolean;
      message: string;
      text: string;
    }>('getSelectedText', {});

    if (response.success && response.data) {
      const text = response.data.text;
      if (!text || text.length === 0) {
        return {
          id: uuidv4(),
          success: true,
          content: [{ type: 'text', text: 'No text is selected.' }],
        };
      }
      return {
        id: uuidv4(),
        success: true,
        content: [
          { type: 'text', text: ` Selected text:\n${text}` },
        ],
      };
    } else {
      return {
        id: uuidv4(),
        success: false,
        content: [{ type: 'text', text: ` Failed to get the selected text: ${response.error}` }],
        error: response.error,
      };
    }
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Error getting the selected text: ${errMsg}` }],
      error: errMsg,
    };
  }
};

// ============================================================
// 7. wps_common_set_selected_text - replace the selected text
// ============================================================

export const setSelectedTextDefinition: ToolDefinition = {
  name: 'wps_common_set_selected_text',
  description: ` Replace the selected text in the current document.

Use for:
- "Replace the selection with xxx"
- "Change the selected text"
- "Replace the selected part with new content"

Features:
- Replaces the current selection with the given text
- Works with Word, Excel and PPT`,
  category: ToolCategory.COMMON,
  inputSchema: {
    type: 'object',
    properties: {
      text: {
        type: 'string',
        description: 'New text to put in place of the selection',
      },
    },
    required: ['text'],
  },
};

export const setSelectedTextHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { text } = args as { text: string };

  if (text === undefined || text === null) {
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: 'The replacement text cannot be empty. Specify the new content' }],
      error: 'Replacement text is empty',
    };
  }

  try {
    const response = await wpsClient.executeMethod<{
      success: boolean;
      message: string;
    }>('setSelectedText', { text });

    if (response.success) {
      return {
        id: uuidv4(),
        success: true,
        content: [
          { type: 'text', text: ` Selected text replaced!${response.data?.message || ''}` },
        ],
      };
    } else {
      return {
        id: uuidv4(),
        success: false,
        content: [{ type: 'text', text: ` Failed to replace the selected text: ${response.error}` }],
        error: response.error,
      };
    }
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Error replacing the selected text: ${errMsg}` }],
      error: errMsg,
    };
  }
};

// ============================================================
// Export all general Tools
// ============================================================

export const generalTools: RegisteredTool[] = [
  { definition: saveDefinition, handler: saveHandler },
  { definition: saveAsDefinition, handler: saveAsHandler },
  { definition: pingDefinition, handler: pingHandler },
  { definition: wireCheckDefinition, handler: wireCheckHandler },
  { definition: getAppInfoDefinition, handler: getAppInfoHandler },
  { definition: getSelectedTextDefinition, handler: getSelectedTextHandler },
  { definition: setSelectedTextDefinition, handler: setSelectedTextHandler },
];

export default generalTools;
