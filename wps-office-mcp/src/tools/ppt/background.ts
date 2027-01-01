/**
 * Input: PPT background, footer and shape parameters
 * Output: background, footer and shape results
 * Pos: PPT background and page information tools. If you change this file, update this header and the README in its folder.
 * PPT background tools - background, page information and advanced shapes
 * Sets backgrounds, slide numbers, footers and dates, duplicates shapes and changes their order
 *
 * Contains:
 * - wps_ppt_set_slide_background: set the slide background (general)
 * - wps_ppt_set_background_color: set the slide background colour
 * - wps_ppt_set_background_image: set the slide background image
 * - wps_ppt_set_slide_number: set slide numbers
 * - wps_ppt_set_ppt_footer: set the PPT footer
 * - wps_ppt_set_ppt_date_time: set the PPT date and time
 * - wps_ppt_duplicate_shape: Duplicate a shape
 * - wps_ppt_set_shape_z_order: set the shape order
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

// ==================== Background (3) ====================

/**
 * set the slide background (general)
 * Supports solid, gradient, image and other backgrounds
 */
export const setSlideBackgroundDefinition: ToolDefinition = {
  name: 'wps_ppt_set_slide_background',
  description: ` Set the slide background, with several background types.

Supported background types (background.type):
- solid: solid colour, needs the color field
- gradient: gradient, needs the colors array
- image: image, needs the imagePath field
- pattern: pattern, needs the pattern and color fields

Use for:
- "Give slide 1 a blue background"
- "Set a gradient background"
- "Use an image as the background"`,
  category: ToolCategory.PRESENTATION,
  inputSchema: {
    type: 'object',
    properties: {
      slideIndex: {
        type: 'number',
        description: 'Slide number (starting from 1)',
      },
      background: {
        type: 'object',
        description: 'Background settings object, with fields such as type/color/colors/imagePath/pattern',
      },
    },
    required: ['slideIndex', 'background'],
  },
};

export const setSlideBackgroundHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { slideIndex, background } = args as {
    slideIndex: number;
    background: Record<string, unknown>;
  };

  try {
    const response = await wpsClient.executeMethod<{
      success: boolean;
      message: string;
    }>(
      'setSlideBackground',
      { slideIndex, background },
      WpsAppType.PRESENTATION
    );

    if (response.success) {
      const bgType = (background.type as string) || 'solid';
      const typeName: Record<string, string> = {
        solid: 'solid colour',
        gradient: 'gradient',
        image: 'Images',
        pattern: 'pattern',
      };

      return {
        id: uuidv4(),
        success: true,
        content: [
          {
            type: 'text',
            text: ` Slide background set!\nSlide: ${slideIndex}\nBackground type: ${typeName[bgType] || bgType}`,
          },
        ],
      };
    } else {
      return {
        id: uuidv4(),
        success: false,
        content: [{ type: 'text', text: ` Failed to set the slide background: ${response.error}` }],
        error: response.error,
      };
    }
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Error setting the slide background: ${errMsg}` }],
      error: errMsg,
    };
  }
};

/**
 * set the slide background colour
 * Shortcut for a solid background
 */
export const setBackgroundColorDefinition: ToolDefinition = {
  name: 'wps_ppt_set_background_color',
  description: ` Set the slide background to a colour.

Use for:
- "Make the background of slide 1 blue"
- "Set the background colour to #FF5733"
- "Make the background white"`,
  category: ToolCategory.PRESENTATION,
  inputSchema: {
    type: 'object',
    properties: {
      slideIndex: {
        type: 'number',
        description: 'Slide number (starting from 1)',
      },
      color: {
        type: 'string',
        description: 'Hexadecimal colour, such as "#FF0000", "#FFFFFF"',
      },
    },
    required: ['slideIndex', 'color'],
  },
};

export const setBackgroundColorHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { slideIndex, color } = args as {
    slideIndex: number;
    color: string;
  };

  try {
    const response = await wpsClient.executeMethod<{
      success: boolean;
      message: string;
    }>(
      'setBackgroundColor',
      { slideIndex, color },
      WpsAppType.PRESENTATION
    );

    if (response.success) {
      return {
        id: uuidv4(),
        success: true,
        content: [
          {
            type: 'text',
            text: ` Background colour set!\nSlide: ${slideIndex}\nColour: ${color}`,
          },
        ],
      };
    } else {
      return {
        id: uuidv4(),
        success: false,
        content: [{ type: 'text', text: ` Failed to set the background colour: ${response.error}` }],
        error: response.error,
      };
    }
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Error setting the background colour: ${errMsg}` }],
      error: errMsg,
    };
  }
};

/**
 * set the slide background image
 * Use an image file as the slide background
 */
export const setBackgroundImageDefinition: ToolDefinition = {
  name: 'wps_ppt_set_background_image',
  description: ` Set an image as the slide background.

Use for:
- "Use this image as the background"
- "Set the background image of slide 2"
- "Make this picture the slide background"`,
  category: ToolCategory.PRESENTATION,
  inputSchema: {
    type: 'object',
    properties: {
      slideIndex: {
        type: 'number',
        description: 'Slide number (starting from 1)',
      },
      imagePath: {
        type: 'string',
        description: 'Full path of the image file',
      },
    },
    required: ['slideIndex', 'imagePath'],
  },
};

export const setBackgroundImageHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { slideIndex, imagePath } = args as {
    slideIndex: number;
    imagePath: string;
  };

  try {
    // Cross-platform parameters: both macOS and Windows read params.path, so send path and filePath
    const response = await wpsClient.executeMethod<{
      success: boolean;
      message: string;
    }>(
      'setBackgroundImage',
      { slideIndex, imagePath, path: imagePath, filePath: imagePath },
      WpsAppType.PRESENTATION
    );

    if (response.success) {
      return {
        id: uuidv4(),
        success: true,
        content: [
          {
            type: 'text',
            text: ` Background image set!\nSlide: ${slideIndex}\nImage: ${imagePath}`,
          },
        ],
      };
    } else {
      return {
        id: uuidv4(),
        success: false,
        content: [{ type: 'text', text: ` Failed to set the background image: ${response.error}` }],
        error: response.error,
      };
    }
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Error setting the background image: ${errMsg}` }],
      error: errMsg,
    };
  }
};

// ==================== Page information (3) ====================

/**
 * set slide numbers
 * Show or hide slide numbers and set the starting number
 */
export const setSlideNumberDefinition: ToolDefinition = {
  name: 'wps_ppt_set_slide_number',
  description: ` Set whether slide numbers show and the starting number.

Use for:
- "Show slide numbers"
- "Hide slide numbers"
- "Start numbering from slide 2"`,
  category: ToolCategory.PRESENTATION,
  inputSchema: {
    type: 'object',
    properties: {
      show: {
        type: 'boolean',
        description: 'Whether to show slide numbers',
      },
      startFrom: {
        type: 'number',
        description: 'Starting number, default 1',
      },
    },
    required: ['show'],
  },
};

export const setSlideNumberHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { show, startFrom } = args as {
    show: boolean;
    startFrom?: number;
  };

  try {
    const response = await wpsClient.executeMethod<{
      success: boolean;
      message: string;
    }>(
      'setSlideNumber',
      { show, startFrom },
      WpsAppType.PRESENTATION
    );

    if (response.success) {
      let text = ` Slide numbers set!\nDisplay: ${show ? 'shown' : 'hidden'}`;
      if (startFrom !== undefined) {
        text += `\n Starting number: ${startFrom}`;
      }

      return {
        id: uuidv4(),
        success: true,
        content: [{ type: 'text', text }],
      };
    } else {
      return {
        id: uuidv4(),
        success: false,
        content: [{ type: 'text', text: ` Failed to set slide numbers: ${response.error}` }],
        error: response.error,
      };
    }
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Error setting slide numbers: ${errMsg}` }],
      error: errMsg,
    };
  }
};

/**
 * set the PPT footer
 * Show or hide the footer text
 */
export const setPptFooterDefinition: ToolDefinition = {
  name: 'wps_ppt_set_ppt_footer',
  description: ` Set the footer text of the presentation.

Use for:
- "Add the footer 'Company name'"
- "Set the footer to 'Confidential'"
- "Hide the footer"`,
  category: ToolCategory.PRESENTATION,
  inputSchema: {
    type: 'object',
    properties: {
      text: {
        type: 'string',
        description: 'Footer text',
      },
      show: {
        type: 'boolean',
        description: 'Whether to show the footer, default true',
      },
    },
    required: ['text'],
  },
};

export const setPptFooterHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { text, show } = args as {
    text: string;
    show?: boolean;
  };

  try {
    const response = await wpsClient.executeMethod<{
      success: boolean;
      message: string;
    }>(
      'setPptFooter',
      { text, show: show !== false },
      WpsAppType.PRESENTATION
    );

    if (response.success) {
      return {
        id: uuidv4(),
        success: true,
        content: [
          {
            type: 'text',
            text: ` Footer set!\nFooter text: ${text}\nDisplay: ${show !== false ? 'shown' : 'hidden'}`,
          },
        ],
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
 * set the PPT date and time
 * Show or hide the date and time and set its format
 */
export const setPptDateTimeDefinition: ToolDefinition = {
  name: 'wps_ppt_set_ppt_date_time',
  description: ` Set the date and time display of the presentation.

Supported date formats (format):
- "YYYY-MM-DD": such as 2026-03-21
- "YYYY/MM/DD": such as 2026/03/21
- "MM/DD/YYYY": such as 03/21/2026
- "DD/MM/YYYY": such as 21/03/2026

Use for:
- "Show the date and time"
- "Make the date update automatically"
- "Hide the date"`,
  category: ToolCategory.PRESENTATION,
  inputSchema: {
    type: 'object',
    properties: {
      show: {
        type: 'boolean',
        description: 'Whether to show the date and time',
      },
      autoUpdate: {
        type: 'boolean',
        description: 'Whether to update the date and time automatically, default true',
      },
      format: {
        type: 'string',
        description: 'Date and time format, such as "YYYY-MM-DD"',
      },
    },
    required: ['show'],
  },
};

export const setPptDateTimeHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { show, autoUpdate, format } = args as {
    show: boolean;
    autoUpdate?: boolean;
    format?: string;
  };

  try {
    const response = await wpsClient.executeMethod<{
      success: boolean;
      message: string;
    }>(
      'setPptDateTime',
      { show, autoUpdate, format },
      WpsAppType.PRESENTATION
    );

    if (response.success) {
      let text = ` Date and time set!\nDisplay: ${show ? 'shown' : 'hidden'}`;
      if (show) {
        text += `\n Automatic update: ${autoUpdate !== false ? 'yes' : 'no'}`;
        if (format) {
          text += `\n Format: ${format}`;
        }
      }

      return {
        id: uuidv4(),
        success: true,
        content: [{ type: 'text', text }],
      };
    } else {
      return {
        id: uuidv4(),
        success: false,
        content: [{ type: 'text', text: ` Failed to set the date and time: ${response.error}` }],
        error: response.error,
      };
    }
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Error setting the date and time: ${errMsg}` }],
      error: errMsg,
    };
  }
};

// ==================== Advanced shapes (2) ====================

/**
 * Duplicate a shape
 * Duplicate a shape on the same slide
 */
export const duplicateShapeDefinition: ToolDefinition = {
  name: 'wps_ppt_duplicate_shape',
  description: ` Duplicate a shape on a slide.

Use for:
- "Duplicate this shape"
- "Make a copy of shape 2 on slide 1"
- "Clone this element"`,
  category: ToolCategory.PRESENTATION,
  inputSchema: {
    type: 'object',
    properties: {
      slideIndex: {
        type: 'number',
        description: 'Slide number (starting from 1)',
      },
      shapeIndex: {
        type: 'number',
        description: 'Index of the shape to duplicate (starting from 1)',
      },
    },
    required: ['slideIndex', 'shapeIndex'],
  },
};

export const duplicateShapeHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { slideIndex, shapeIndex } = args as {
    slideIndex: number;
    shapeIndex: number;
  };

  try {
    const response = await wpsClient.executeMethod<{
      success: boolean;
      message: string;
      newShapeIndex?: number;
    }>(
      'duplicateShape',
      { slideIndex, shapeIndex },
      WpsAppType.PRESENTATION
    );

    if (response.success) {
      let text = ` Shape duplicated!\nSlide: ${slideIndex}\nSource shape: ${shapeIndex}`;
      if (response.data?.newShapeIndex) {
        text += `\n New shape index: ${response.data.newShapeIndex}`;
      }

      return {
        id: uuidv4(),
        success: true,
        content: [{ type: 'text', text }],
      };
    } else {
      return {
        id: uuidv4(),
        success: false,
        content: [{ type: 'text', text: ` Failed to duplicate the shape: ${response.error}` }],
        error: response.error,
      };
    }
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Error duplicating the shape: ${errMsg}` }],
      error: errMsg,
    };
  }
};

/**
 * set the shape order
 * Change the stacking order of a shape on a slide
 */
export const setShapeZOrderDefinition: ToolDefinition = {
  name: 'wps_ppt_set_shape_z_order',
  description: ` Set the stacking order of a shape on a slide (Z order).

Supported operations (order):
- front: bring to front
- back: send to back
- forward: bring forward one level
- backward: send backward one level

Use for:
- "Bring this shape to the front"
- "Send the shape to the back"
- "bring forward one level"`,
  category: ToolCategory.PRESENTATION,
  inputSchema: {
    type: 'object',
    properties: {
      slideIndex: {
        type: 'number',
        description: 'Slide number (starting from 1)',
      },
      shapeIndex: {
        type: 'number',
        description: 'Shape index (starting from 1)',
      },
      order: {
        type: 'string',
        description: 'Stacking operation',
        enum: ['front', 'back', 'forward', 'backward'],
      },
    },
    required: ['slideIndex', 'shapeIndex', 'order'],
  },
};

export const setShapeZOrderHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { slideIndex, shapeIndex, order } = args as {
    slideIndex: number;
    shapeIndex: number;
    order: string;
  };

  try {
    const response = await wpsClient.executeMethod<{
      success: boolean;
      message: string;
    }>(
      'setShapeZOrder',
      { slideIndex, shapeIndex, order },
      WpsAppType.PRESENTATION
    );

    if (response.success) {
      const orderName: Record<string, string> = {
        front: 'bring to front',
        back: 'send to back',
        forward: 'bring forward one level',
        backward: 'send backward one level',
      };

      return {
        id: uuidv4(),
        success: true,
        content: [
          {
            type: 'text',
            text: ` Shape order changed!\nSlide: ${slideIndex}\nShape: ${shapeIndex}\nOperation: ${orderName[order] || order}`,
          },
        ],
      };
    } else {
      return {
        id: uuidv4(),
        success: false,
        content: [{ type: 'text', text: ` Failed to change the shape order: ${response.error}` }],
        error: response.error,
      };
    }
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Error changing the shape order: ${errMsg}` }],
      error: errMsg,
    };
  }
};

/**
 * Export all background, page information and advanced shape Tools
 */
export const backgroundTools: RegisteredTool[] = [
  { definition: setSlideBackgroundDefinition, handler: setSlideBackgroundHandler },
  { definition: setBackgroundColorDefinition, handler: setBackgroundColorHandler },
  { definition: setBackgroundImageDefinition, handler: setBackgroundImageHandler },
  { definition: setSlideNumberDefinition, handler: setSlideNumberHandler },
  { definition: setPptFooterDefinition, handler: setPptFooterHandler },
  { definition: setPptDateTimeDefinition, handler: setPptDateTimeHandler },
  { definition: duplicateShapeDefinition, handler: duplicateShapeHandler },
  { definition: setShapeZOrderDefinition, handler: setShapeZOrderHandler },
];

export default backgroundTools;
