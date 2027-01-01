/**
 * Input: PPT slide parameters
 * Output: slide operation results
 * Pos: PPT slide tools. If you change this file, update this header and the README in its folder.
 * PPT slide tools
 * Adds and beautifies slides, and unifies fonts
 *
 * Contains:
 * - wps_ppt_add_slide: add a slide
 * - wps_ppt_beautify: beautify slides (core feature)
 * - wps_ppt_unify_font: Use one font
 * - wps_ppt_set_font_color: set the text colour
 * - wps_ppt_align_objects: align the objects on a slide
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
 * add a slide
 * Layout, position, title and content can be given
 */
export const addSlideDefinition: ToolDefinition = {
  name: 'wps_ppt_add_slide',
  description: ` Add a slide to the presentation.

Supported layouts:
- title: title slide
- title_content: title and content (most common)
- blank: blank
- two_column: two columns
- comparison: comparison

Use for:
- "Add a new slide to the PPT"
- "Add a title slide"
- "Insert a slide after slide 3"`,
  category: ToolCategory.PRESENTATION,
  inputSchema: {
    type: 'object',
    properties: {
      layout: {
        type: 'string',
        description: 'Slide layout types',
        enum: ['title', 'title_content', 'blank', 'two_column', 'comparison'],
      },
      position: {
        type: 'number',
        description: 'Position (slide number). Added at the end if left out',
      },
      title: {
        type: 'string',
        description: 'Slide title',
      },
      content: {
        type: 'string',
        description: 'Slide content (for layouts with a content area)',
      },
    },
    required: [],
  },
};

export const addSlideHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { layout, position, title, content } = args as {
    layout?: string;
    position?: number;
    title?: string;
    content?: string;
  };

  try {
    const response = await wpsClient.executeMethod<{
      success: boolean;
      message: string;
      slideIndex: number;
      layout: string;
    }>(
      'addSlide',
      {
        layout: layout || 'title_content',
        position,
        title,
        content,
      },
      WpsAppType.PRESENTATION
    );

    if (response.success && response.data) {
      const layoutName = {
        title: 'title slide',
        title_content: 'title and content',
        blank: 'blank',
        two_column: 'two columns',
        comparison: 'comparison',
      }[response.data.layout] || response.data.layout;

      return {
        id: uuidv4(),
        success: true,
        content: [
          {
            type: 'text',
            text: ` Slide added!\nPosition: ${response.data.slideIndex}\nLayout: ${layoutName}${title ? `\nTitle: ${title}` : ''}`,
          },
        ],
      };
    } else {
      return {
        id: uuidv4(),
        success: false,
        content: [{ type: 'text', text: ` Failed to add a slide: ${response.error}` }],
        error: response.error,
      };
    }
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Error adding the slide: ${errMsg}` }],
      error: errMsg,
    };
  }
};

/**
 * Beautify slides
 * Improve layout, colours, fonts and spacing in one step
 */
export const beautifyDefinition: ToolDefinition = {
  name: 'wps_ppt_beautify',
  description: ` Beautify slides in one step: layout, colours, fonts and spacing.

Supported colour schemes:
- business: business (dark blue + grey)
- tech: tech (blue + green)
- creative: creative (coral red + gold)
- minimal: minimal (black, white and grey)

Beautification includes:
- Use one font
- apply a colour scheme
- elements aligned
- spacing improved

Use for:
- "Make this slide look better: PPT"
- "Improve it in a business style"
- "Make the PPT look nicer"`,
  category: ToolCategory.PRESENTATION,
  inputSchema: {
    type: 'object',
    properties: {
      slide_index: {
        type: 'number',
        description: 'Slide to beautify. Defaults to the current slide',
      },
      color_scheme: {
        type: 'string',
        description: 'Colour scheme',
        enum: ['business', 'tech', 'creative', 'minimal'],
      },
      font: {
        type: 'string',
        description: 'Font to use throughout, such as "Microsoft YaHei" or "Source Han Sans"',
      },
      beautify_all: {
        type: 'boolean',
        description: 'Whether to beautify all slides. Default false, only the given slide',
      },
    },
    required: [],
  },
};

export const beautifyHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { slide_index, color_scheme, font, beautify_all } = args as {
    slide_index?: number;
    color_scheme?: string;
    font?: string;
    beautify_all?: boolean;
  };

  try {
    const response = await wpsClient.executeMethod<{
      success: boolean;
      message: string;
      slideIndex: number | string;
      operations: Array<{
        operation: string;
        count: number;
        details?: string;
      }>;
    }>(
      'beautifySlide',
      {
        slideIndex: beautify_all ? 'all' : slide_index,
        style: {
          colorScheme: color_scheme || 'business',
          font: font || 'Microsoft YaHei',
        },
      },
      WpsAppType.PRESENTATION
    );

    if (response.success && response.data) {
      const result = response.data;
      const schemeName = {
        business: 'business',
        tech: 'tech',
        creative: 'creative',
        minimal: 'minimal',
      }[color_scheme || 'business'] || color_scheme;

      let output = ` Slides beautified!\n`;
      output += ` Scope: ${beautify_all ? 'all slides' : `slide ${result.slideIndex}`}\n`;
      output += ` Colour scheme: ${schemeName}\n`;
      output += ` Font: ${font || 'Microsoft YaHei'}\n\n`;
      output += ` Changes:\n`;

      result.operations.forEach((op) => {
        const opName = {
          unify_font: 'Use one font',
          apply_color_scheme: 'colours applied',
          align: 'elements aligned',
          optimize_spacing: 'spacing improved',
        }[op.operation] || op.operation;
        output += `- ${opName}: ${op.count} elements processed\n`;
      });

      return {
        id: uuidv4(),
        success: true,
        content: [{ type: 'text', text: output }],
      };
    } else {
      return {
        id: uuidv4(),
        success: false,
        content: [{ type: 'text', text: ` Failed to beautify the slide: ${response.error}` }],
        error: response.error,
      };
    }
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Error beautifying the slides: ${errMsg}` }],
      error: errMsg,
    };
  }
};

/**
 * Use one font
 * One font across the presentation is the basis of a good-looking PPT
 */
export const unifyFontDefinition: ToolDefinition = {
  name: 'wps_ppt_unify_font',
  description: ` Use one font across all slides in the presentation.

Use for:
- "Change the font on every slide to Microsoft YaHei"
- "Use one font"
- "Change the font"

Common fonts:
- Microsoft YaHei: modern and clean, good for business, supports Chinese
- Source Han Sans: open source and free, supports Chinese
- SimHei: traditional and formal Chinese font
- SimSun: Chinese font for formal documents `,
  category: ToolCategory.PRESENTATION,
  inputSchema: {
    type: 'object',
    properties: {
      font_name: {
        type: 'string',
        description: 'Font to use, such as "Microsoft YaHei" or "Source Han Sans"',
      },
      slide_index: {
        type: 'number',
        description: 'Only process this slide. All slides if left out',
      },
      include_title: {
        type: 'boolean',
        description: 'Whether to include titles, default true',
      },
      include_body: {
        type: 'boolean',
        description: 'Whether to include body text, default true',
      },
    },
    required: ['font_name'],
  },
};

export const unifyFontHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { font_name, slide_index, include_title, include_body } = args as {
    font_name: string;
    slide_index?: number;
    include_title?: boolean;
    include_body?: boolean;
  };

  try {
    const response = await wpsClient.executeMethod<{
      success: boolean;
      message: string;
      font: string;
      count: number;
      slideCount: number;
    }>(
      'unifyFont',
      {
        fontName: font_name,
        slideIndex: slide_index,
        includeTitle: include_title !== false,
        includeBody: include_body !== false,
      },
      WpsAppType.PRESENTATION
    );

    if (response.success && response.data) {
      const result = response.data;

      return {
        id: uuidv4(),
        success: true,
        content: [
          {
            type: 'text',
            text: ` Fonts unified!\nFont: ${result.font}\nSlides: ${result.slideCount}\nText boxes changed: ${result.count}`,
          },
        ],
      };
    } else {
      return {
        id: uuidv4(),
        success: false,
        content: [{ type: 'text', text: ` Failed to unify fonts: ${response.error}` }],
        error: response.error,
      };
    }
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Error unifying fonts: ${errMsg}` }],
      error: errMsg,
    };
  }
};

/**
 * set the text colour
 * Change the text colour of a shape on a slide
 */
export const setFontColorDefinition: ToolDefinition = {
  name: 'wps_ppt_set_font_color',
  description: ` Set the text colour of a shape on a slide.

Use for:
- "Make the title red"
- "Make the text of text box 1 on slide 2 blue"
- "Change the text colour"`,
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
      color: {
        type: 'string',
        description: 'Colour, in hexadecimal such as "#FF0000" or a name such as "red"',
      },
    },
    required: ['slideIndex', 'shapeIndex', 'color'],
  },
};

export const setFontColorHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { slideIndex, shapeIndex, color } = args as {
    slideIndex: number;
    shapeIndex: number;
    color: string;
  };

  try {
    const response = await wpsClient.executeMethod<{
      success: boolean;
      message: string;
    }>(
      'setFontColor', // NOTE: macOS not implemented, Windows only
      { slideIndex, shapeIndex, color },
      WpsAppType.PRESENTATION
    );

    if (response.success) {
      return {
        id: uuidv4(),
        success: true,
        content: [
          {
            type: 'text',
            text: ` Text colour set!\nSlide: ${slideIndex}\nShape: ${shapeIndex}\nColour: ${color}`,
          },
        ],
      };
    } else {
      return {
        id: uuidv4(),
        success: false,
        content: [{ type: 'text', text: ` Failed to set the text colour: ${response.error}` }],
        error: response.error,
      };
    }
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Error setting the text colour: ${errMsg}` }],
      error: errMsg,
    };
  }
};

/**
 * align the objects on a slide
 * Supports several alignments
 */
export const alignObjectsDefinition: ToolDefinition = {
  name: 'wps_ppt_align_objects',
  description: ` Align the objects on a slide.

Supported alignments:
- left: align left
- center: centre horizontally
- right: right-align
- top: align top
- middle: centre vertically
- bottom: align bottom
- distribute_h: distribute horizontally
- distribute_v: distribute vertically

Use for:
- "Centre these elements"
- "Align all objects to the left"
- "Distribute these shapes evenly"`,
  category: ToolCategory.PRESENTATION,
  inputSchema: {
    type: 'object',
    properties: {
      slideIndex: {
        type: 'number',
        description: 'Slide number (starting from 1)',
      },
      alignment: {
        type: 'string',
        description: 'Alignment',
        enum: ['left', 'center', 'right', 'top', 'middle', 'bottom', 'distribute_h', 'distribute_v'],
      },
    },
    required: ['slideIndex', 'alignment'],
  },
};

export const alignObjectsHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { slideIndex, alignment } = args as {
    slideIndex: number;
    alignment: string;
  };

  try {
    const response = await wpsClient.executeMethod<{
      success: boolean;
      message: string;
      count?: number;
    }>(
      'alignShapes',
      { slideIndex, alignment },
      WpsAppType.PRESENTATION
    );

    if (response.success) {
      const alignName: Record<string, string> = {
        left: 'align left',
        center: 'centre horizontally',
        right: 'right-align',
        top: 'align top',
        middle: 'centre vertically',
        bottom: 'align bottom',
        distribute_h: 'distribute horizontally',
        distribute_v: 'distribute vertically',
      };

      return {
        id: uuidv4(),
        success: true,
        content: [
          {
            type: 'text',
            text: ` Objects aligned!\nSlide: ${slideIndex}\nAlignment: ${alignName[alignment] || alignment}${response.data?.count ? `\nObjects: ${response.data.count}` : ''}`,
          },
        ],
      };
    } else {
      return {
        id: uuidv4(),
        success: false,
        content: [{ type: 'text', text: ` Failed to align the objects: ${response.error}` }],
        error: response.error,
      };
    }
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Error aligning the objects: ${errMsg}` }],
      error: errMsg,
    };
  }
};

/**
 * Export all slide Tools
 */
export const slideTools: RegisteredTool[] = [
  { definition: addSlideDefinition, handler: addSlideHandler },
  { definition: beautifyDefinition, handler: beautifyHandler },
  { definition: unifyFontDefinition, handler: unifyFontHandler },
  { definition: setFontColorDefinition, handler: setFontColorHandler },
  { definition: alignObjectsDefinition, handler: alignObjectsHandler },
];

export default slideTools;
