/**
 * Input: text box and title parameters
 * Output: text box results
 * Pos: PPT text box and title tools. If you change this file, update this header and the README in its folder.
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
 * Delete a text box
 */
export const deleteTextboxDefinition: ToolDefinition = {
  name: 'wps_ppt_delete_textbox',
  description: 'Delete a text box from a slide.',
  category: ToolCategory.PRESENTATION,
  inputSchema: {
    type: 'object',
    properties: {
      slideIndex: { type: 'number', description: 'Slide index (starting from 1)' },
      textboxIndex: { type: 'number', description: 'Text box index' },
    },
    required: ['slideIndex', 'textboxIndex'],
  },
};

export const deleteTextboxHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { slideIndex, textboxIndex } = args as { slideIndex: number; textboxIndex: number };
  try {
    const response = await wpsClient.executeMethod<{ message: string }>(
      'deleteTextBox',
      { slideIndex, textboxIndex },
      WpsAppType.PRESENTATION
    );
    if (!response.success) {
      return { id: uuidv4(), success: false, content: [{ type: 'text', text: ` Failed to delete the text box: ${response.error}` }], error: response.error };
    }
    return { id: uuidv4(), success: true, content: [{ type: 'text', text: ` Text box ${textboxIndex} on slide ${slideIndex} deleted ` }] };
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return { id: uuidv4(), success: false, content: [{ type: 'text', text: ` Error deleting the text box: ${errMsg}` }], error: errMsg };
  }
};

/**
 * List the text boxes
 */
export const getTextboxesDefinition: ToolDefinition = {
  name: 'wps_ppt_get_textboxes',
  description: 'List all text boxes on a slide.',
  category: ToolCategory.PRESENTATION,
  inputSchema: {
    type: 'object',
    properties: {
      slideIndex: { type: 'number', description: 'Slide index (starting from 1)' },
    },
    required: ['slideIndex'],
  },
};

export const getTextboxesHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { slideIndex } = args as { slideIndex: number };
  try {
    const response = await wpsClient.executeMethod<{ textboxes: unknown[] }>(
      'getTextBoxes',
      { slideIndex },
      WpsAppType.PRESENTATION
    );
    if (!response.success) {
      return { id: uuidv4(), success: false, content: [{ type: 'text', text: ` Failed to list the text boxes: ${response.error}` }], error: response.error };
    }
    return { id: uuidv4(), success: true, content: [{ type: 'text', text: ` Text boxes on slide ${slideIndex}:\n${JSON.stringify(response.data?.textboxes || [], null, 2)}` }] };
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return { id: uuidv4(), success: false, content: [{ type: 'text', text: ` Error listing the text boxes: ${errMsg}` }], error: errMsg };
  }
};

/**
 * Set the text of a text box
 */
export const setTextboxTextDefinition: ToolDefinition = {
  name: 'wps_ppt_set_textbox_text',
  description: 'Set the text of a text box.',
  category: ToolCategory.PRESENTATION,
  inputSchema: {
    type: 'object',
    properties: {
      slideIndex: { type: 'number', description: 'Slide index (starting from 1)' },
      textboxIndex: { type: 'number', description: 'Text box index' },
      text: { type: 'string', description: 'Text' },
    },
    required: ['slideIndex', 'textboxIndex', 'text'],
  },
};

export const setTextboxTextHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { slideIndex, textboxIndex, text } = args as {
    slideIndex: number; textboxIndex: number; text: string;
  };
  try {
    const response = await wpsClient.executeMethod<{ message: string }>(
      'setTextBoxText',
      { slideIndex, textboxIndex, text },
      WpsAppType.PRESENTATION
    );
    if (!response.success) {
      return { id: uuidv4(), success: false, content: [{ type: 'text', text: ` Failed to set the text box content: ${response.error}` }], error: response.error };
    }
    return { id: uuidv4(), success: true, content: [{ type: 'text', text: ` Text box content updated ` }] };
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return { id: uuidv4(), success: false, content: [{ type: 'text', text: ` Error setting the text box content: ${errMsg}` }], error: errMsg };
  }
};

/**
 * Set the style of a text box
 */
export const setTextboxStyleDefinition: ToolDefinition = {
  name: 'wps_ppt_set_textbox_style',
  description: 'Set the style of a text box (font size, colour, bold and more).',
  category: ToolCategory.PRESENTATION,
  inputSchema: {
    type: 'object',
    properties: {
      slideIndex: { type: 'number', description: 'Slide index (starting from 1)' },
      textboxIndex: { type: 'number', description: 'Text box index' },
      style: {
        type: 'object',
        description: 'Style object with fontSize/fontColor/bold/italic/align and more',
      },
    },
    required: ['slideIndex', 'textboxIndex', 'style'],
  },
};

export const setTextboxStyleHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { slideIndex, textboxIndex, style } = args as {
    slideIndex: number; textboxIndex: number; style: Record<string, unknown>;
  };
  try {
    const response = await wpsClient.executeMethod<{ message: string }>(
      'setTextBoxStyle',
      { slideIndex, textboxIndex, style },
      WpsAppType.PRESENTATION
    );
    if (!response.success) {
      return { id: uuidv4(), success: false, content: [{ type: 'text', text: ` Failed to set the text box style: ${response.error}` }], error: response.error };
    }
    return { id: uuidv4(), success: true, content: [{ type: 'text', text: ` Text box style updated ` }] };
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return { id: uuidv4(), success: false, content: [{ type: 'text', text: ` Error setting the text box style: ${errMsg}` }], error: errMsg };
  }
};

/**
 * Get the slide title
 */
export const getSlideTitleDefinition: ToolDefinition = {
  name: 'wps_ppt_get_slide_title',
  description: 'Get the title of a slide.',
  category: ToolCategory.PRESENTATION,
  inputSchema: {
    type: 'object',
    properties: {
      slideIndex: { type: 'number', description: 'Slide index (starting from 1)' },
    },
    required: ['slideIndex'],
  },
};

export const getSlideTitleHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { slideIndex } = args as { slideIndex: number };
  try {
    const response = await wpsClient.executeMethod<{ title: string }>(
      'getSlideTitle',
      { slideIndex },
      WpsAppType.PRESENTATION
    );
    if (!response.success) {
      return { id: uuidv4(), success: false, content: [{ type: 'text', text: ` Failed to get the title: ${response.error}` }], error: response.error };
    }
    return { id: uuidv4(), success: true, content: [{ type: 'text', text: ` Title of slide ${slideIndex}: ${response.data?.title || 'no title'}` }] };
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return { id: uuidv4(), success: false, content: [{ type: 'text', text: ` Error getting the title: ${errMsg}` }], error: errMsg };
  }
};

/**
 * Set the slide subtitle
 */
export const setSlideSubtitleDefinition: ToolDefinition = {
  name: 'wps_ppt_set_slide_subtitle',
  description: 'Set the subtitle of a slide.',
  category: ToolCategory.PRESENTATION,
  inputSchema: {
    type: 'object',
    properties: {
      slideIndex: { type: 'number', description: 'Slide index (starting from 1)' },
      subtitle: { type: 'string', description: 'Subtitle' },
    },
    required: ['slideIndex', 'subtitle'],
  },
};

export const setSlideSubtitleHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { slideIndex, subtitle } = args as { slideIndex: number; subtitle: string };
  try {
    const response = await wpsClient.executeMethod<{ message: string }>(
      'setSlideSubtitle',
      { slideIndex, subtitle },
      WpsAppType.PRESENTATION
    );
    if (!response.success) {
      return { id: uuidv4(), success: false, content: [{ type: 'text', text: ` Failed to set the subtitle: ${response.error}` }], error: response.error };
    }
    return { id: uuidv4(), success: true, content: [{ type: 'text', text: ` Subtitle of slide ${slideIndex} set ` }] };
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return { id: uuidv4(), success: false, content: [{ type: 'text', text: ` Error setting the subtitle: ${errMsg}` }], error: errMsg };
  }
};

/**
 * Set the slide body content
 */
export const setSlideContentDefinition: ToolDefinition = {
  name: 'wps_ppt_set_slide_content',
  description: 'Set the body content area of a slide.',
  category: ToolCategory.PRESENTATION,
  inputSchema: {
    type: 'object',
    properties: {
      slideIndex: { type: 'number', description: 'Slide index (starting from 1)' },
      content: { type: 'string', description: 'Body text' },
    },
    required: ['slideIndex', 'content'],
  },
};

export const setSlideContentHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { slideIndex, content } = args as { slideIndex: number; content: string };
  try {
    const response = await wpsClient.executeMethod<{ message: string }>(
      'setSlideContent',
      { slideIndex, content },
      WpsAppType.PRESENTATION
    );
    if (!response.success) {
      return { id: uuidv4(), success: false, content: [{ type: 'text', text: ` Failed to set the body content: ${response.error}` }], error: response.error };
    }
    return { id: uuidv4(), success: true, content: [{ type: 'text', text: ` Body content of slide ${slideIndex} set ` }] };
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return { id: uuidv4(), success: false, content: [{ type: 'text', text: ` Error setting the body content: ${errMsg}` }], error: errMsg };
  }
};

/**
 * Export all text box and title Tools
 */
export const textboxTools: RegisteredTool[] = [
  { definition: deleteTextboxDefinition, handler: deleteTextboxHandler },
  { definition: getTextboxesDefinition, handler: getTextboxesHandler },
  { definition: setTextboxTextDefinition, handler: setTextboxTextHandler },
  { definition: setTextboxStyleDefinition, handler: setTextboxStyleHandler },
  { definition: getSlideTitleDefinition, handler: getSlideTitleHandler },
  { definition: setSlideSubtitleDefinition, handler: setSlideSubtitleHandler },
  { definition: setSlideContentDefinition, handler: setSlideContentHandler },
];

export default textboxTools;
