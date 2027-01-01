/**
 * Input: slide operation parameters
 * Output: slide operation results
 * Pos: PPT slide operation tools. If you change this file, update this header and the README in its folder.
 *
 * Slide operation tools - delete, copy, move, query, switch, layout and notes
 *
 * Contains:
 * - wps_ppt_delete_slide: delete a slide
 * - wps_ppt_duplicate_slide: Duplicate a slide
 * - wps_ppt_move_slide: Move a slide to a position
 * - wps_ppt_get_slide_count: get the number of slides
 * - wps_ppt_get_slide_info: get slide details
 * - wps_ppt_switch_slide: Switch to a slide
 * - wps_ppt_set_slide_layout: set the slide layout
 * - wps_ppt_get_slide_notes: get the slide notes
 * - wps_ppt_set_slide_notes: Set the slide notes
 * - wps_ppt_add_shape: Add a shape
 * - wps_ppt_set_shape_style: Set the shape style
 * - wps_ppt_add_textbox: Add a text box
 * - wps_ppt_set_slide_title: Set the slide title
 * - wps_ppt_insert_image: Insert an image
 * - wps_ppt_set_shape_text: set the shape text
 * - wps_ppt_set_animation: set an element animation
 * - wps_ppt_set_background: Set the slide background
 * - wps_ppt_set_slide_size: set the slide size
 * - wps_ppt_set_transition: Set the slide transition
 * - wps_ppt_add_chart: Insert a chart on a slide
 * - wps_ppt_set_shape_fill: set the shape fill colour
 * - wps_ppt_add_speaker_notes: add speaker notes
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
// 1. wps_ppt_delete_slide - delete a slide
// ============================================================

export const deleteSlideDefinition: ToolDefinition = {
  name: 'wps_ppt_delete_slide',
  description: ` Delete a slide.

Use for:
- "Delete slide 3"
- "Delete the last slide"
- "Remove the extra slides"`,
  category: ToolCategory.PRESENTATION,
  inputSchema: {
    type: 'object',
    properties: {
      slideIndex: {
        type: 'number',
        description: 'Index of the slide to delete (starting from 1)',
      },
    },
    required: ['slideIndex'],
  },
};

export const deleteSlideHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { slideIndex } = args as { slideIndex: number };

  try {
    const response = await wpsClient.executeMethod<{
      success: boolean;
      message: string;
    }>(
      'deleteSlide',
      { slideIndex },
      WpsAppType.PRESENTATION
    );

    if (response.success) {
      return {
        id: uuidv4(),
        success: true,
        content: [
          {
            type: 'text',
            text: ` Slide deleted!\nDeleted: slide ${slideIndex}`,
          },
        ],
      };
    } else {
      return {
        id: uuidv4(),
        success: false,
        content: [{ type: 'text', text: ` Failed to delete the slide: ${response.error}` }],
        error: response.error,
      };
    }
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Error deleting the slide: ${errMsg}` }],
      error: errMsg,
    };
  }
};

// ============================================================
// 2. wps_ppt_duplicate_slide - Duplicate a slide
// ============================================================

export const duplicateSlideDefinition: ToolDefinition = {
  name: 'wps_ppt_duplicate_slide',
  description: ` Duplicate a slide and insert the copy after it.

Use for:
- "Copy slide 2"
- "Make another copy of this slide"
- "Clone the current slide"`,
  category: ToolCategory.PRESENTATION,
  inputSchema: {
    type: 'object',
    properties: {
      slideIndex: {
        type: 'number',
        description: 'Index of the slide to copy (starting from 1)',
      },
    },
    required: ['slideIndex'],
  },
};

export const duplicateSlideHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { slideIndex } = args as { slideIndex: number };

  try {
    const response = await wpsClient.executeMethod<{
      success: boolean;
      message: string;
      newSlideIndex: number;
    }>(
      'duplicateSlide',
      { slideIndex },
      WpsAppType.PRESENTATION
    );

    if (response.success && response.data) {
      return {
        id: uuidv4(),
        success: true,
        content: [
          {
            type: 'text',
            text: ` Slide duplicated!\nSource slide: ${slideIndex}\nCopy at: ${response.data.newSlideIndex}`,
          },
        ],
      };
    } else {
      return {
        id: uuidv4(),
        success: false,
        content: [{ type: 'text', text: ` Failed to copy the slide: ${response.error}` }],
        error: response.error,
      };
    }
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Error copying the slide: ${errMsg}` }],
      error: errMsg,
    };
  }
};

// ============================================================
// 3. wps_ppt_move_slide - Move a slide to a position
// ============================================================

export const moveSlideDefinition: ToolDefinition = {
  name: 'wps_ppt_move_slide',
  description: ` Move a slide to a position.

Use for:
- "Move slide 5 to position 2"
- "Move the last slide to the front"
- "Change the slide order"`,
  category: ToolCategory.PRESENTATION,
  inputSchema: {
    type: 'object',
    properties: {
      fromIndex: {
        type: 'number',
        description: 'Original position (starting from 1)',
      },
      toIndex: {
        type: 'number',
        description: 'Target position (starting from 1)',
      },
    },
    required: ['fromIndex', 'toIndex'],
  },
};

export const moveSlideHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { fromIndex, toIndex } = args as {
    fromIndex: number;
    toIndex: number;
  };

  try {
    const response = await wpsClient.executeMethod<{
      success: boolean;
      message: string;
    }>(
      'moveSlide',
      { fromIndex, toIndex },
      WpsAppType.PRESENTATION
    );

    if (response.success) {
      return {
        id: uuidv4(),
        success: true,
        content: [
          {
            type: 'text',
            text: ` Slide moved!\nFrom ${fromIndex} → to ${toIndex}`,
          },
        ],
      };
    } else {
      return {
        id: uuidv4(),
        success: false,
        content: [{ type: 'text', text: ` Failed to move the slide: ${response.error}` }],
        error: response.error,
      };
    }
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Error moving the slide: ${errMsg}` }],
      error: errMsg,
    };
  }
};

// ============================================================
// 4. wps_ppt_get_slide_count - get the number of slides
// ============================================================

export const getSlideCountDefinition: ToolDefinition = {
  name: 'wps_ppt_get_slide_count',
  description: ` Get the total number of slides in the presentation.

Use for:
- "How many slides are there?"
- "PPT has how many slides?"
- "Show the number of slides"`,
  category: ToolCategory.PRESENTATION,
  inputSchema: {
    type: 'object',
    properties: {},
    required: [],
  },
};

export const getSlideCountHandler: ToolHandler = async (
  _args: Record<string, unknown>
): Promise<ToolCallResult> => {
  try {
    const response = await wpsClient.executeMethod<{
      success: boolean;
      message: string;
      count: number;
    }>(
      'getSlideCount',
      {},
      WpsAppType.PRESENTATION
    );

    if (response.success && response.data) {
      return {
        id: uuidv4(),
        success: true,
        content: [
          {
            type: 'text',
            text: ` The current presentation has ${response.data.count} slides `,
          },
        ],
      };
    } else {
      return {
        id: uuidv4(),
        success: false,
        content: [{ type: 'text', text: ` Failed to get the number of slides: ${response.error}` }],
        error: response.error,
      };
    }
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Error getting the number of slides: ${errMsg}` }],
      error: errMsg,
    };
  }
};

// ============================================================
// 5. wps_ppt_get_slide_info - get slide details
// ============================================================

export const getSlideInfoDefinition: ToolDefinition = {
  name: 'wps_ppt_get_slide_info',
  description: ` Get slide details, including layout and element list.

Use for:
- "Show the information for slide 3"
- "What is on this slide?"
- "Get the slide details"`,
  category: ToolCategory.PRESENTATION,
  inputSchema: {
    type: 'object',
    properties: {
      slideIndex: {
        type: 'number',
        description: 'Slide index (starting from 1)',
      },
    },
    required: ['slideIndex'],
  },
};

export const getSlideInfoHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { slideIndex } = args as { slideIndex: number };

  try {
    const response = await wpsClient.executeMethod<{
      success: boolean;
      message: string;
      slideIndex: number;
      layout: string;
      shapesCount: number;
      shapes: Array<{
        name: string;
        type: string;
        text?: string;
      }>;
    }>(
      'getSlideInfo',
      { slideIndex },
      WpsAppType.PRESENTATION
    );

    if (response.success && response.data) {
      const info = response.data;
      let output = ` Slide ${info.slideIndex}:\n`;
      output += ` Layout: ${info.layout}\n`;
      output += ` Elements: ${info.shapesCount}\n`;

      if (info.shapes && info.shapes.length > 0) {
        output += `\n Element list:\n`;
        info.shapes.forEach((shape, i) => {
          output += `  ${i + 1}. [${shape.type}] ${shape.name}`;
          if (shape.text) {
            output += ` - "${shape.text.substring(0, 50)}${shape.text.length > 50 ? '...' : ''}"`;
          }
          output += '\n';
        });
      }

      return {
        id: uuidv4(),
        success: true,
        content: [{ type: 'text', text: output }],
      };
    } else {
      return {
        id: uuidv4(),
        success: false,
        content: [{ type: 'text', text: ` Failed to get the slide details: ${response.error}` }],
        error: response.error,
      };
    }
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Error getting the slide details: ${errMsg}` }],
      error: errMsg,
    };
  }
};

// ============================================================
// 6. wps_ppt_switch_slide - Switch to a slide
// ============================================================

export const switchSlideDefinition: ToolDefinition = {
  name: 'wps_ppt_switch_slide',
  description: ` Switch to a slide.

Use for:
- "Go to slide 5"
- "Jump to the last slide"
- "Show slide 1"`,
  category: ToolCategory.PRESENTATION,
  inputSchema: {
    type: 'object',
    properties: {
      slideIndex: {
        type: 'number',
        description: 'Index of the target slide (starting from 1)',
      },
    },
    required: ['slideIndex'],
  },
};

export const switchSlideHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { slideIndex } = args as { slideIndex: number };

  try {
    const response = await wpsClient.executeMethod<{
      success: boolean;
      message: string;
    }>(
      'switchSlide',
      { slideIndex },
      WpsAppType.PRESENTATION
    );

    if (response.success) {
      return {
        id: uuidv4(),
        success: true,
        content: [
          {
            type: 'text',
            text: ` Switched to slide ${slideIndex}`,
          },
        ],
      };
    } else {
      return {
        id: uuidv4(),
        success: false,
        content: [{ type: 'text', text: ` Failed to switch slide: ${response.error}` }],
        error: response.error,
      };
    }
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Error switching slide: ${errMsg}` }],
      error: errMsg,
    };
  }
};

// ============================================================
// 7. wps_ppt_set_slide_layout - set the slide layout
// ============================================================

export const setSlideLayoutDefinition: ToolDefinition = {
  name: 'wps_ppt_set_slide_layout',
  description: ` Set the slide layout.

Supported layouts:
- title: title slide
- title_content: title and content
- blank: blank
- two_column: two columns
- comparison: comparison
- section_header: section header
- title_only: title only

Use for:
- "Make this a blank slide"
- "Set it to two columns"
- "Change it to the title slide layout"`,
  category: ToolCategory.PRESENTATION,
  inputSchema: {
    type: 'object',
    properties: {
      slideIndex: {
        type: 'number',
        description: 'Slide index (starting from 1)',
      },
      layout: {
        type: 'string',
        description: 'Layout name',
      },
    },
    required: ['slideIndex', 'layout'],
  },
};

export const setSlideLayoutHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { slideIndex, layout } = args as {
    slideIndex: number;
    layout: string;
  };

  try {
    const response = await wpsClient.executeMethod<{
      success: boolean;
      message: string;
    }>(
      'setSlideLayout',
      { slideIndex, layout },
      WpsAppType.PRESENTATION
    );

    if (response.success) {
      const layoutName: Record<string, string> = {
        title: 'title slide',
        title_content: 'title and content',
        blank: 'blank',
        two_column: 'two columns',
        comparison: 'comparison',
        section_header: 'section header',
        title_only: 'title only',
      };

      return {
        id: uuidv4(),
        success: true,
        content: [
          {
            type: 'text',
            text: ` Slide layout set!\nSlide: ${slideIndex}\nLayout: ${layoutName[layout] || layout}`,
          },
        ],
      };
    } else {
      return {
        id: uuidv4(),
        success: false,
        content: [{ type: 'text', text: ` Failed to set the slide layout: ${response.error}` }],
        error: response.error,
      };
    }
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Error setting the slide layout: ${errMsg}` }],
      error: errMsg,
    };
  }
};

// ============================================================
// 8. wps_ppt_get_slide_notes - get the slide notes
// ============================================================

export const getSlideNotesDefinition: ToolDefinition = {
  name: 'wps_ppt_get_slide_notes',
  description: ` Get the notes of a slide.

Use for:
- "Show the notes on slide 3"
- "Read the speaker notes"
- "Does this slide have notes?"`,
  category: ToolCategory.PRESENTATION,
  inputSchema: {
    type: 'object',
    properties: {
      slideIndex: {
        type: 'number',
        description: 'Slide index (starting from 1)',
      },
    },
    required: ['slideIndex'],
  },
};

export const getSlideNotesHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { slideIndex } = args as { slideIndex: number };

  try {
    const response = await wpsClient.executeMethod<{
      success: boolean;
      message: string;
      notes: string;
    }>(
      'getSlideNotes',
      { slideIndex },
      WpsAppType.PRESENTATION
    );

    if (response.success && response.data) {
      const notes = response.data.notes;
      return {
        id: uuidv4(),
        success: true,
        content: [
          {
            type: 'text',
            text: notes
              ? ` Notes on slide ${slideIndex}:\n${notes}`
              : ` Slide ${slideIndex} has no notes `,
          },
        ],
      };
    } else {
      return {
        id: uuidv4(),
        success: false,
        content: [{ type: 'text', text: ` Failed to get the slide notes: ${response.error}` }],
        error: response.error,
      };
    }
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Error getting the slide notes: ${errMsg}` }],
      error: errMsg,
    };
  }
};

// ============================================================
// 9. wps_ppt_set_slide_notes - Set the slide notes
// ============================================================

export const setSlideNotesDefinition: ToolDefinition = {
  name: 'wps_ppt_set_slide_notes',
  description: ` Set the notes of a slide, used as speaking prompts.

Use for:
- "Add notes to slide 1"
- "Write some speaking prompts"
- "Change the notes"`,
  category: ToolCategory.PRESENTATION,
  inputSchema: {
    type: 'object',
    properties: {
      slideIndex: {
        type: 'number',
        description: 'Slide index (starting from 1)',
      },
      notes: {
        type: 'string',
        description: 'Notes text',
      },
    },
    required: ['slideIndex', 'notes'],
  },
};

export const setSlideNotesHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { slideIndex, notes } = args as {
    slideIndex: number;
    notes: string;
  };

  try {
    const response = await wpsClient.executeMethod<{
      success: boolean;
      message: string;
    }>(
      'setSlideNotes',
      { slideIndex, notes },
      WpsAppType.PRESENTATION
    );

    if (response.success) {
      return {
        id: uuidv4(),
        success: true,
        content: [
          {
            type: 'text',
            text: ` Slide notes set!\nSlide: ${slideIndex}\nNotes: "${notes.substring(0, 80)}${notes.length > 80 ? '...' : ''}"`,
          },
        ],
      };
    } else {
      return {
        id: uuidv4(),
        success: false,
        content: [{ type: 'text', text: ` Failed to set the slide notes: ${response.error}` }],
        error: response.error,
      };
    }
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Error setting the slide notes: ${errMsg}` }],
      error: errMsg,
    };
  }
};

// ============================================================
// 10. wps_ppt_add_shape - Add a shape
// ============================================================

export const addShapeDefinition: ToolDefinition = {
  name: 'wps_ppt_add_shape',
  description: ` Add a shape to a slide.

Supported shapes:
- rectangle: rectangle
- oval: oval
- triangle: triangle
- diamond: diamond
- pentagon: pentagon
- hexagon: hexagon
- arrow: arrow
- star: star
- heart: heart
- cloud: cloud

Use for:
- "Add a rectangle to slide 1"
- "Insert a blue circle"
- "Add an arrow with text"`,
  category: ToolCategory.PRESENTATION,
  inputSchema: {
    type: 'object',
    properties: {
      slideIndex: {
        type: 'number',
        description: 'Slide index (starting from 1), default 1',
      },
      type: {
        type: 'string',
        description: 'Shape type',
        enum: ['rectangle', 'oval', 'triangle', 'diamond', 'pentagon', 'hexagon', 'arrow', 'star', 'heart', 'cloud'],
      },
      left: {
        type: 'number',
        description: 'Left offset (pixels), default 100',
      },
      top: {
        type: 'number',
        description: 'Top offset (pixels), default 100',
      },
      width: {
        type: 'number',
        description: 'Width (pixels), default 100',
      },
      height: {
        type: 'number',
        description: 'Height (pixels), default 100',
      },
      text: {
        type: 'string',
        description: 'Text inside the shape',
      },
      fillColor: {
        type: 'string',
        description: 'Fill colour in hexadecimal, such as #FF0000',
      },
    },
    required: [],
  },
};

export const addShapeHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { slideIndex, type, left, top, width, height, text, fillColor } = args as {
    slideIndex?: number;
    type?: string;
    left?: number;
    top?: number;
    width?: number;
    height?: number;
    text?: string;
    fillColor?: string;
  };

  try {
    const response = await wpsClient.executeMethod<{
      success: boolean;
      message: string;
      name: string;
      slideIndex: number;
    }>(
      'addShape',
      {
        slideIndex: slideIndex || 1,
        type: type || 'rectangle',
        left: left || 100,
        top: top || 100,
        width: width || 100,
        height: height || 100,
        text,
        fillColor,
      },
      WpsAppType.PRESENTATION
    );

    if (response.success && response.data) {
      const shapeNameMap: Record<string, string> = {
        rectangle: 'rectangle', oval: 'oval', triangle: 'triangle', diamond: 'diamond',
        pentagon: 'pentagon', hexagon: 'hexagon', arrow: 'arrow', star: 'star',
        heart: 'heart', cloud: 'cloud',
      };
      const typeName = shapeNameMap[type || 'rectangle'] || type;

      return {
        id: uuidv4(),
        success: true,
        content: [
          {
            type: 'text',
            text: ` Shape added!\nSlide: ${response.data.slideIndex}\nShape type: ${typeName}\nShape name: ${response.data.name}${text ? `\nText: ${text}` : ''}${fillColor ? `\nFill colour: ${fillColor}` : ''}`,
          },
        ],
      };
    } else {
      return {
        id: uuidv4(),
        success: false,
        content: [{ type: 'text', text: ` Failed to add the shape: ${response.error}` }],
        error: response.error,
      };
    }
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Error adding the shape: ${errMsg}` }],
      error: errMsg,
    };
  }
};

// ============================================================
// 11. wps_ppt_set_shape_style - Set the shape style
// ============================================================

export const setShapeStyleDefinition: ToolDefinition = {
  name: 'wps_ppt_set_shape_style',
  description: ` Set the style of a shape on a slide, including fill colour, border colour and border weight.

Use for:
- "Make the rectangle red"
- "Give the shape a blue border"
- "Change the shape style"`,
  category: ToolCategory.PRESENTATION,
  inputSchema: {
    type: 'object',
    properties: {
      slideIndex: {
        type: 'number',
        description: 'Slide index (starting from 1), default 1',
      },
      name: {
        type: 'string',
        description: 'Shape name (from getSlideInfo)',
      },
      shapeIndex: {
        type: 'number',
        description: 'Shape index (use this or name)',
      },
      fillColor: {
        type: 'string',
        description: 'Fill colour in hexadecimal, such as #FF0000',
      },
      lineColor: {
        type: 'string',
        description: 'Border colour in hexadecimal, such as #000000',
      },
      lineWidth: {
        type: 'number',
        description: 'Border weight (points)',
      },
    },
    required: [],
  },
};

export const setShapeStyleHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { slideIndex, name, shapeIndex, fillColor, lineColor, lineWidth } = args as {
    slideIndex?: number;
    name?: string;
    shapeIndex?: number;
    fillColor?: string;
    lineColor?: string;
    lineWidth?: number;
  };

  try {
    const response = await wpsClient.executeMethod<{
      success: boolean;
      message: string;
      name: string;
    }>(
      'setShapeStyle',
      {
        slideIndex: slideIndex || 1,
        name,
        shapeIndex,
        fillColor,
        lineColor,
        lineWidth,
      },
      WpsAppType.PRESENTATION
    );

    if (response.success && response.data) {
      let output = ` Shape style set!\nShape: ${response.data.name}`;
      if (fillColor) output += `\n Fill colour: ${fillColor}`;
      if (lineColor) output += `\n Border colour: ${lineColor}`;
      if (lineWidth) output += `\n Border weight: ${lineWidth}pt`;

      return {
        id: uuidv4(),
        success: true,
        content: [{ type: 'text', text: output }],
      };
    } else {
      return {
        id: uuidv4(),
        success: false,
        content: [{ type: 'text', text: ` Failed to set the shape style: ${response.error}` }],
        error: response.error,
      };
    }
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Error setting the shape style: ${errMsg}` }],
      error: errMsg,
    };
  }
};

// ============================================================
// 12. wps_ppt_add_textbox - Add a text box
// ============================================================

export const addTextboxDefinition: ToolDefinition = {
  name: 'wps_ppt_add_textbox',
  description: ` Add a text box to a slide.

Use for:
- "Add a text box to slide 1"
- "Insert a text box with a title in it"
- "Add a text box and set the font size"`,
  category: ToolCategory.PRESENTATION,
  inputSchema: {
    type: 'object',
    properties: {
      slideIndex: {
        type: 'number',
        description: 'Slide index (starting from 1), default 1',
      },
      left: {
        type: 'number',
        description: 'Left offset (pixels), default 100',
      },
      top: {
        type: 'number',
        description: 'Top offset (pixels), default 100',
      },
      width: {
        type: 'number',
        description: 'Width (pixels), default 200',
      },
      height: {
        type: 'number',
        description: 'Height (pixels), default 50',
      },
      text: {
        type: 'string',
        description: 'Text box content',
      },
      fontSize: {
        type: 'number',
        description: 'Font size',
      },
      fontName: {
        type: 'string',
        description: 'Font name, such as "Microsoft YaHei"',
      },
    },
    required: [],
  },
};

export const addTextboxHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { slideIndex, left, top, width, height, text, fontSize, fontName } = args as {
    slideIndex?: number;
    left?: number;
    top?: number;
    width?: number;
    height?: number;
    text?: string;
    fontSize?: number;
    fontName?: string;
  };

  try {
    const response = await wpsClient.executeMethod<{
      success: boolean;
      message: string;
      name: string;
      slideIndex: number;
    }>(
      'addTextBox',
      {
        slideIndex: slideIndex || 1,
        left: left || 100,
        top: top || 100,
        width: width || 200,
        height: height || 50,
        text,
        fontSize,
        fontName,
      },
      WpsAppType.PRESENTATION
    );

    if (response.success && response.data) {
      return {
        id: uuidv4(),
        success: true,
        content: [
          {
            type: 'text',
            text: ` Text box added!\nSlide: ${response.data.slideIndex}\nName: ${response.data.name}${text ? `\nContent: "${text}"` : ''}${fontSize ? `\nFont size: ${fontSize}` : ''}${fontName ? `\nFont: ${fontName}` : ''}`,
          },
        ],
      };
    } else {
      return {
        id: uuidv4(),
        success: false,
        content: [{ type: 'text', text: ` Failed to add a text box: ${response.error}` }],
        error: response.error,
      };
    }
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Error adding the text box: ${errMsg}` }],
      error: errMsg,
    };
  }
};

// ============================================================
// 13. wps_ppt_set_slide_title - Set the slide title
// ============================================================

export const setSlideTitleDefinition: ToolDefinition = {
  name: 'wps_ppt_set_slide_title',
  description: ` Set the title of a slide.

Use for:
- "Change the title of slide 1 to 'Annual review'"
- "Set the title to 'Project progress'"
- "Change the slide title"`,
  category: ToolCategory.PRESENTATION,
  inputSchema: {
    type: 'object',
    properties: {
      slideIndex: {
        type: 'number',
        description: 'Slide index (starting from 1), default 1',
      },
      title: {
        type: 'string',
        description: 'Title text',
      },
    },
    required: ['title'],
  },
};

export const setSlideTitleHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { slideIndex, title } = args as {
    slideIndex?: number;
    title: string;
  };

  try {
    const response = await wpsClient.executeMethod<{
      success: boolean;
      message: string;
      slideIndex: number;
      title: string;
    }>(
      'setSlideTitle',
      {
        slideIndex: slideIndex || 1,
        title,
      },
      WpsAppType.PRESENTATION
    );

    if (response.success && response.data) {
      return {
        id: uuidv4(),
        success: true,
        content: [
          {
            type: 'text',
            text: ` Slide title set!\nSlide: ${response.data.slideIndex}\nTitle: "${response.data.title}"`,
          },
        ],
      };
    } else {
      return {
        id: uuidv4(),
        success: false,
        content: [{ type: 'text', text: ` Failed to set the slide title: ${response.error}` }],
        error: response.error,
      };
    }
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Error setting the slide title: ${errMsg}` }],
      error: errMsg,
    };
  }
};

// ============================================================
// 14. wps_ppt_insert_image - Insert an image
// ============================================================

export const insertImageDefinition: ToolDefinition = {
  name: 'wps_ppt_insert_image',
  description: ` Insert an image on a slide.

Use for:
- "Insert an image on slide 1"
- "Add a picture to the slide"
- "Put this image in the PPT"`,
  category: ToolCategory.PRESENTATION,
  inputSchema: {
    type: 'object',
    properties: {
      slideIndex: {
        type: 'number',
        description: 'Slide index (starting from 1), default 1',
      },
      path: {
        type: 'string',
        description: 'Full path of the image file',
      },
      left: {
        type: 'number',
        description: 'Left offset (pixels), default 100',
      },
      top: {
        type: 'number',
        description: 'Top offset (pixels), default 100',
      },
      width: {
        type: 'number',
        description: 'Width (pixels). Keeps the original size if left out',
      },
      height: {
        type: 'number',
        description: 'Height (pixels). Keeps the original size if left out',
      },
    },
    required: ['path'],
  },
};

export const insertImageHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { slideIndex, path, left, top, width, height } = args as {
    slideIndex?: number;
    path: string;
    left?: number;
    top?: number;
    width?: number;
    height?: number;
  };

  try {
    const response = await wpsClient.executeMethod<{
      success: boolean;
      message: string;
      name: string;
      path: string;
    }>(
      'insertPptImage',
      {
        slideIndex: slideIndex || 1,
        path,
        left: left || 100,
        top: top || 100,
        width: width || -1,
        height: height || -1,
      },
      WpsAppType.PRESENTATION
    );

    if (response.success && response.data) {
      return {
        id: uuidv4(),
        success: true,
        content: [
          {
            type: 'text',
            text: ` Image inserted!\nSlide: ${slideIndex || 1}\nImage name: ${response.data.name}\nImage path: ${response.data.path}`,
          },
        ],
      };
    } else {
      return {
        id: uuidv4(),
        success: false,
        content: [{ type: 'text', text: ` Failed to insert the image: ${response.error}` }],
        error: response.error,
      };
    }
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

// ============================================================
// 15. wps_ppt_set_shape_text - set the shape text
// ============================================================

export const setShapeTextDefinition: ToolDefinition = {
  name: 'wps_ppt_set_shape_text',
  description: ` Set the text of a shape on a slide.

Use for:
- "Change the text of shape 2 on slide 1 to 'Sales'"
- "Change the text in the shape"`,
  category: ToolCategory.PRESENTATION,
  inputSchema: {
    type: 'object',
    properties: {
      slideIndex: { type: 'number', description: 'Slide index (starting from 1)' },
      shapeIndex: { type: 'number', description: 'Shape index (starting from 1)' },
      text: { type: 'string', description: 'Text to set' },
    },
    required: ['slideIndex', 'shapeIndex', 'text'],
  },
};

export const setShapeTextHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { slideIndex, shapeIndex, text } = args as {
    slideIndex: number;
    shapeIndex: number;
    text: string;
  };

  try {
    const response = await wpsClient.executeMethod<{
      success: boolean;
      message: string;
      name: string;
    }>(
      'setShapeText',
      { slideIndex, shapeIndex, text },
      WpsAppType.PRESENTATION
    );

    if (response.success && response.data) {
      return {
        id: uuidv4(),
        success: true,
        content: [{ type: 'text', text: ` Shape text set!\nShape: ${response.data.name}\nText: "${text}"` }],
      };
    } else {
      return {
        id: uuidv4(),
        success: false,
        content: [{ type: 'text', text: ` Failed to set the shape text: ${response.error}` }],
        error: response.error,
      };
    }
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Error setting the shape text: ${errMsg}` }],
      error: errMsg,
    };
  }
};

// ============================================================
// 16. wps_ppt_set_animation - set an element animation
// ============================================================

export const setAnimationDefinition: ToolDefinition = {
  name: 'wps_ppt_set_animation',
  description: ` Set the animation of an element on a slide.

Supported animations:
- fadeIn: fade in
- flyIn: fly in
- wipeIn: wipe
- zoomIn: zoom in
- bounceIn: bounce in
- spinIn: spin in
- fadeOut: fade
- flyOut: fly out

Use for:
- "Add a fade-in animation to element 2 on slide 1"
- "Set a fly-in effect"
- "Add a bounce animation to the shape"`,
  category: ToolCategory.PRESENTATION,
  inputSchema: {
    type: 'object',
    properties: {
      slideIndex: {
        type: 'number',
        description: 'Slide index (starting from 1)',
      },
      shapeIndex: {
        type: 'number',
        description: 'Shape index (starting from 1)',
      },
      animationType: {
        type: 'string',
        description: 'Animation type, such as fadeIn, flyIn, wipeIn, zoomIn, bounceIn, spinIn, fadeOut, flyOut',
      },
    },
    required: ['slideIndex', 'shapeIndex', 'animationType'],
  },
};

export const setAnimationHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { slideIndex, shapeIndex, animationType } = args as {
    slideIndex: number;
    shapeIndex: number;
    animationType: string;
  };

  try {
    const response = await wpsClient.executeMethod<{
      success: boolean;
      message: string;
    }>(
      'addAnimation',
      { slideIndex, shapeIndex, animationType },
      WpsAppType.PRESENTATION
    );

    if (response.success) {
      const animNameMap: Record<string, string> = {
        fadeIn: 'fade in', flyIn: 'fly in', wipeIn: 'wipe in', zoomIn: 'zoom in',
        bounceIn: 'bounce in', spinIn: 'spin in', fadeOut: 'fade out', flyOut: 'fly out',
      };

      return {
        id: uuidv4(),
        success: true,
        content: [
          {
            type: 'text',
            text: ` Animation set!\nSlide: ${slideIndex}\nShape: ${shapeIndex}\nAnimation: ${animNameMap[animationType] || animationType}`,
          },
        ],
      };
    } else {
      return {
        id: uuidv4(),
        success: false,
        content: [{ type: 'text', text: ` Failed to set the animation: ${response.error}` }],
        error: response.error,
      };
    }
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Error setting the animation: ${errMsg}` }],
      error: errMsg,
    };
  }
};

// ============================================================
// 17. wps_ppt_set_background - Set the slide background
// ============================================================

export const setBackgroundDefinition: ToolDefinition = {
  name: 'wps_ppt_set_background',
  description: ` Set the background colour or image of a slide.

Use for:
- "Make the background of slide 1 blue"
- "set the slide background image"
- "Change the background colour to #FF0000"`,
  category: ToolCategory.PRESENTATION,
  inputSchema: {
    type: 'object',
    properties: {
      slideIndex: {
        type: 'number',
        description: 'Slide index (starting from 1)',
      },
      color: {
        type: 'string',
        description: 'Background colour in hexadecimal, such as #FF0000 (use this or imagePath)',
      },
      imagePath: {
        type: 'string',
        description: 'Background image path (use this or color)',
      },
    },
    required: ['slideIndex'],
  },
};

export const setBackgroundHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { slideIndex, color, imagePath } = args as {
    slideIndex: number;
    color?: string;
    imagePath?: string;
  };

  try {
    // Cross-platform parameters: Windows setSlideBackground reads $p.imagePath, so path and filePath are sent as well
    const response = await wpsClient.executeMethod<{
      success: boolean;
      message: string;
    }>(
      'setSlideBackground',
      {
        slideIndex,
        color,
        imagePath,
        ...(imagePath ? { path: imagePath, filePath: imagePath } : {}),
      },
      WpsAppType.PRESENTATION
    );

    if (response.success) {
      let detail = '';
      if (color) detail = ` Background colour: ${color}`;
      else if (imagePath) detail = ` Background image: ${imagePath}`;

      return {
        id: uuidv4(),
        success: true,
        content: [
          {
            type: 'text',
            text: ` Slide background set!\nSlide: ${slideIndex}\n${detail}`,
          },
        ],
      };
    } else {
      return {
        id: uuidv4(),
        success: false,
        content: [{ type: 'text', text: ` Failed to set the background: ${response.error}` }],
        error: response.error,
      };
    }
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Error setting the background: ${errMsg}` }],
      error: errMsg,
    };
  }
};

// ============================================================
// 18. wps_ppt_set_slide_size - set the slide size
// ============================================================

export const setSlideSizeDefinition: ToolDefinition = {
  name: 'wps_ppt_set_slide_size',
  description: ` Set the slide size of the presentation.

Common sizes:
- Standard (4:3): width 960, height 720
- Widescreen (16:9): width 960, height 540
- Widescreen (16:10): width 960, height 600
- A4 landscape: width 1123, height 794
- A4 portrait: width 794, height 1123

Use for:
- "Change the PPT to 16:9 widescreen"
- "Set the slides to A4"
- "Change the slide size"`,
  category: ToolCategory.PRESENTATION,
  inputSchema: {
    type: 'object',
    properties: {
      width: {
        type: 'number',
        description: 'Slide width (pixels)',
      },
      height: {
        type: 'number',
        description: 'Slide height (pixels)',
      },
    },
    required: ['width', 'height'],
  },
};

export const setSlideSizeHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { width, height } = args as {
    width: number;
    height: number;
  };

  try {
    const response = await wpsClient.executeMethod<{
      success: boolean;
      message: string;
    }>(
      'setSlideSize', // NOTE: macOS not implemented, Windows only
      { width, height },
      WpsAppType.PRESENTATION
    );

    if (response.success) {
      return {
        id: uuidv4(),
        success: true,
        content: [
          {
            type: 'text',
            text: ` Slide size set!\nWidth: ${width}px\nHeight: ${height}px`,
          },
        ],
      };
    } else {
      return {
        id: uuidv4(),
        success: false,
        content: [{ type: 'text', text: ` Failed to set the slide size: ${response.error}` }],
        error: response.error,
      };
    }
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Error setting the slide size: ${errMsg}` }],
      error: errMsg,
    };
  }
};

// ============================================================
// 19. wps_ppt_set_transition - Set the slide transition
// ============================================================

export const setTransitionDefinition: ToolDefinition = {
  name: 'wps_ppt_set_transition',
  description: ` Set the slide transition.

Supported transitions:
- fade: fade
- push: push
- wipe: wipe
- split: split
- reveal: reveal
- cover: cover
- dissolve: dissolve
- curtains: curtains

Use for:
- "Set a fade transition on slide 2"
- "Set the slide transition to push"
- "Change the transition animation"`,
  category: ToolCategory.PRESENTATION,
  inputSchema: {
    type: 'object',
    properties: {
      slideIndex: {
        type: 'number',
        description: 'Slide index (starting from 1)',
      },
      transition: {
        type: 'string',
        description: 'Transition type, such as fade, push, wipe, split, reveal, cover, dissolve, curtains',
      },
    },
    required: ['slideIndex', 'transition'],
  },
};

export const setTransitionHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { slideIndex, transition } = args as {
    slideIndex: number;
    transition: string;
  };

  try {
    const response = await wpsClient.executeMethod<{
      success: boolean;
      message: string;
    }>(
      'setSlideTransition',
      { slideIndex, transition },
      WpsAppType.PRESENTATION
    );

    if (response.success) {
      const transNameMap: Record<string, string> = {
        fade: 'fade', push: 'push', wipe: 'wipe', split: 'split',
        reveal: 'reveal', cover: 'cover', dissolve: 'dissolve', curtains: 'curtains',
      };

      return {
        id: uuidv4(),
        success: true,
        content: [
          {
            type: 'text',
            text: ` Transition set!\nSlide: ${slideIndex}\nTransition: ${transNameMap[transition] || transition}`,
          },
        ],
      };
    } else {
      return {
        id: uuidv4(),
        success: false,
        content: [{ type: 'text', text: ` Failed to set the transition: ${response.error}` }],
        error: response.error,
      };
    }
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Error setting the transition: ${errMsg}` }],
      error: errMsg,
    };
  }
};

// ============================================================
// 20. wps_ppt_add_chart - Insert a chart on a slide
// ============================================================

export const addChartDefinition: ToolDefinition = {
  name: 'wps_ppt_add_chart',
  description: ` Insert a chart on a slide.

Supported chart types:
- bar: column
- line: line
- pie: pie
- scatter: scatter
- area: area
- doughnut: donut

Use for:
- "Insert a column chart on slide 1"
- "Add a pie chart to show the data"
- "Insert a line chart to show the trend"`,
  category: ToolCategory.PRESENTATION,
  inputSchema: {
    type: 'object',
    properties: {
      slideIndex: {
        type: 'number',
        description: 'Slide index (starting from 1)',
      },
      chartType: {
        type: 'string',
        description: 'Chart type, such as bar, line, pie, scatter, area, doughnut',
      },
      data: {
        type: 'array',
        description: 'Chart data array. Each item has a label and a value',
        items: {
          type: 'object',
          properties: {
            label: { type: 'string', description: 'Data label' },
            value: { type: 'number', description: 'Data value' },
          },
        },
      },
    },
    required: ['slideIndex', 'chartType', 'data'],
  },
};

export const addChartHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { slideIndex, chartType, data } = args as {
    slideIndex: number;
    chartType: string;
    data: Array<{ label: string; value: number }>;
  };

  try {
    const response = await wpsClient.executeMethod<{
      success: boolean;
      message: string;
      chartId?: string;
    }>(
      'insertPptChart',
      { slideIndex, chartType, data },
      WpsAppType.PRESENTATION
    );

    if (response.success) {
      const chartNameMap: Record<string, string> = {
        bar: 'column', line: 'line', pie: 'pie', scatter: 'scatter',
        area: 'area', doughnut: 'donut',
      };

      return {
        id: uuidv4(),
        success: true,
        content: [
          {
            type: 'text',
            text: ` Chart inserted!\nSlide: ${slideIndex}\nChart type: ${chartNameMap[chartType] || chartType}\nData points: ${data.length}`,
          },
        ],
      };
    } else {
      return {
        id: uuidv4(),
        success: false,
        content: [{ type: 'text', text: ` Failed to insert the chart: ${response.error}` }],
        error: response.error,
      };
    }
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Error inserting the chart: ${errMsg}` }],
      error: errMsg,
    };
  }
};

// ============================================================
// 21. wps_ppt_set_shape_fill - set the shape fill colour
// ============================================================

export const setShapeFillDefinition: ToolDefinition = {
  name: 'wps_ppt_set_shape_fill',
  description: ` Set the fill colour of a shape on a slide.

Use for:
- "Fill shape 2 on slide 1 with red"
- "Change the shape background to #00FF00"
- "Set the fill colour of the shape"`,
  category: ToolCategory.PRESENTATION,
  inputSchema: {
    type: 'object',
    properties: {
      slideIndex: { type: 'number', description: 'Slide index (starting from 1)' },
      shapeIndex: { type: 'number', description: 'Shape index (starting from 1)' },
      color: { type: 'string', description: 'Fill colour in hexadecimal, such as #FF0000' },
    },
    required: ['slideIndex', 'shapeIndex', 'color'],
  },
};

export const setShapeFillHandler: ToolHandler = async (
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
      name?: string;
    }>(
      'setShapeFill', // NOTE: macOS not implemented, Windows only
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
            text: ` Shape fill colour set!\nSlide: ${slideIndex}\nShape: ${shapeIndex}\nFill colour: ${color}`,
          },
        ],
      };
    } else {
      return {
        id: uuidv4(),
        success: false,
        content: [{ type: 'text', text: ` Failed to set the shape fill: ${response.error}` }],
        error: response.error,
      };
    }
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Error setting the shape fill: ${errMsg}` }],
      error: errMsg,
    };
  }
};

// ============================================================
// 22. wps_ppt_add_speaker_notes - add speaker notes
// ============================================================

export const addSpeakerNotesDefinition: ToolDefinition = {
  name: 'wps_ppt_add_speaker_notes',
  description: ` Add or append speaker notes to a slide.

Use for:
- "Add speaker notes to slide 1"
- "Write prompts in the notes"
- "Append a speaking prompt to slide 3"`,
  category: ToolCategory.PRESENTATION,
  inputSchema: {
    type: 'object',
    properties: {
      slideIndex: { type: 'number', description: 'Slide index (starting from 1)' },
      notes: { type: 'string', description: 'Speaker notes text' },
    },
    required: ['slideIndex', 'notes'],
  },
};

export const addSpeakerNotesHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { slideIndex, notes } = args as {
    slideIndex: number;
    notes: string;
  };

  try {
    const response = await wpsClient.executeMethod<{
      success: boolean;
      message: string;
    }>(
      'setSlideNotes',
      { slideIndex, notes },
      WpsAppType.PRESENTATION
    );

    if (response.success) {
      return {
        id: uuidv4(),
        success: true,
        content: [
          {
            type: 'text',
            text: ` Speaker notes added!\nSlide: ${slideIndex}\nNotes: "${notes.length > 50 ? notes.substring(0, 50) + '...' : notes}"`,
          },
        ],
      };
    } else {
      return {
        id: uuidv4(),
        success: false,
        content: [{ type: 'text', text: ` Failed to add speaker notes: ${response.error}` }],
        error: response.error,
      };
    }
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Error adding speaker notes: ${errMsg}` }],
      error: errMsg,
    };
  }
};

// ============================================================
// Export all slide operation Tools
// ============================================================

export const slideOpsTools: RegisteredTool[] = [
  { definition: deleteSlideDefinition, handler: deleteSlideHandler },
  { definition: duplicateSlideDefinition, handler: duplicateSlideHandler },
  { definition: moveSlideDefinition, handler: moveSlideHandler },
  { definition: getSlideCountDefinition, handler: getSlideCountHandler },
  { definition: getSlideInfoDefinition, handler: getSlideInfoHandler },
  { definition: switchSlideDefinition, handler: switchSlideHandler },
  { definition: setSlideLayoutDefinition, handler: setSlideLayoutHandler },
  { definition: getSlideNotesDefinition, handler: getSlideNotesHandler },
  { definition: setSlideNotesDefinition, handler: setSlideNotesHandler },
  { definition: addShapeDefinition, handler: addShapeHandler },
  { definition: setShapeStyleDefinition, handler: setShapeStyleHandler },
  { definition: addTextboxDefinition, handler: addTextboxHandler },
  { definition: setSlideTitleDefinition, handler: setSlideTitleHandler },
  { definition: insertImageDefinition, handler: insertImageHandler },
  { definition: setShapeTextDefinition, handler: setShapeTextHandler },
  { definition: setAnimationDefinition, handler: setAnimationHandler },
  { definition: setBackgroundDefinition, handler: setBackgroundHandler },
  { definition: setSlideSizeDefinition, handler: setSlideSizeHandler },
  { definition: setTransitionDefinition, handler: setTransitionHandler },
  { definition: addChartDefinition, handler: addChartHandler },
  { definition: setShapeFillDefinition, handler: setShapeFillHandler },
  { definition: addSpeakerNotesDefinition, handler: addSpeakerNotesHandler },
];

export default slideOpsTools;
