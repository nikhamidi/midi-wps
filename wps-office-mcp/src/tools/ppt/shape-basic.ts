/**
 * Input: PPT shape parameters (delete, list, position, shadow, gradient, border, transparency, align, distribute, group)
 * Output: shape results
 * Pos: PPT basic shape tools. If you change this file, update this header and the README in its folder.
 * PPT basic shape tools
 * Deletes, lists, positions, styles, aligns, distributes and groups shapes
 *
 * Contains:
 * - wps_ppt_delete_shape: Delete a shape
 * - wps_ppt_get_shapes: list the shapes on a slide
 * - wps_ppt_set_shape_position: set the position and size of a shape
 * - wps_ppt_set_shape_shadow: set a shape shadow
 * - wps_ppt_set_shape_gradient: Set a shape gradient fill
 * - wps_ppt_set_shape_border: Set a shape border
 * - wps_ppt_set_shape_transparency: Set the shape transparency
 * - wps_ppt_align_shapes: Align several shapes
 * - wps_ppt_distribute_shapes: distribute several shapes evenly
 * - wps_ppt_group_shapes: group several shapes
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

// ==================== 1. Delete a shape ====================

export const deleteShapeDefinition: ToolDefinition = {
  name: 'wps_ppt_delete_shape',
  description: ` Delete a shape from a slide.

Use for:
- "Delete shape 3 on slide 2"
- "Remove this shape"`,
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
    },
    required: ['slideIndex', 'shapeIndex'],
  },
};

export const deleteShapeHandler: ToolHandler = async (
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
    }>(
      'deleteShape',
      { slideIndex, shapeIndex },
      WpsAppType.PRESENTATION
    );

    if (response.success) {
      return {
        id: uuidv4(),
        success: true,
        content: [
          {
            type: 'text',
            text: ` Shape deleted!\nSlide: ${slideIndex}\nShape: ${shapeIndex}`,
          },
        ],
      };
    } else {
      return {
        id: uuidv4(),
        success: false,
        content: [{ type: 'text', text: ` Failed to delete the shape: ${response.error}` }],
        error: response.error,
      };
    }
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Error deleting the shape: ${errMsg}` }],
      error: errMsg,
    };
  }
};

// ==================== 2. List the shapes ====================

export const getShapesDefinition: ToolDefinition = {
  name: 'wps_ppt_get_shapes',
  description: ` List all shapes on a slide.

Returns the type, position and size of each shape.

Use for:
- "Which shapes are on this slide?"
- "List all elements on slide 3"`,
  category: ToolCategory.PRESENTATION,
  inputSchema: {
    type: 'object',
    properties: {
      slideIndex: {
        type: 'number',
        description: 'Slide number (starting from 1)',
      },
    },
    required: ['slideIndex'],
  },
};

export const getShapesHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { slideIndex } = args as {
    slideIndex: number;
  };

  try {
    const response = await wpsClient.executeMethod<{
      success: boolean;
      message: string;
      shapes: Array<{
        index: number;
        name: string;
        type: string;
        left: number;
        top: number;
        width: number;
        height: number;
      }>;
    }>(
      'getShapes',
      { slideIndex },
      WpsAppType.PRESENTATION
    );

    if (response.success && response.data) {
      const shapes = response.data.shapes;
      let output = ` Shapes on slide ${slideIndex} (${shapes.length} in total):\n\n`;
      shapes.forEach((s) => {
        output += `[${s.index}] ${s.name} (${s.type})\n`;
        output += `    Position: (${s.left}, ${s.top}) Size: ${s.width} x ${s.height}\n`;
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
        content: [{ type: 'text', text: ` Failed to list the shapes: ${response.error}` }],
        error: response.error,
      };
    }
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Error listing the shapes: ${errMsg}` }],
      error: errMsg,
    };
  }
};

// ==================== 3. Set the shape position ====================

export const setShapePositionDefinition: ToolDefinition = {
  name: 'wps_ppt_set_shape_position',
  description: ` Set the position and size of a shape on a slide.

Use for:
- "Move this shape to the top left"
- "Resize the shape"
- "Set the shape position to (100, 200)"`,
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
      left: {
        type: 'number',
        description: 'Left offset (points)',
      },
      top: {
        type: 'number',
        description: 'Top offset (points)',
      },
      width: {
        type: 'number',
        description: 'Width (points), optional',
      },
      height: {
        type: 'number',
        description: 'Height (points), optional',
      },
    },
    required: ['slideIndex', 'shapeIndex', 'left', 'top'],
  },
};

export const setShapePositionHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { slideIndex, shapeIndex, left, top, width, height } = args as {
    slideIndex: number;
    shapeIndex: number;
    left: number;
    top: number;
    width?: number;
    height?: number;
  };

  try {
    const response = await wpsClient.executeMethod<{
      success: boolean;
      message: string;
    }>(
      'setShapePosition',
      { slideIndex, shapeIndex, left, top, width, height },
      WpsAppType.PRESENTATION
    );

    if (response.success) {
      let text = ` Shape position set!\nSlide: ${slideIndex}\nShape: ${shapeIndex}\nPosition: (${left}, ${top})`;
      if (width !== undefined) text += `\n Width: ${width}`;
      if (height !== undefined) text += `\n Height: ${height}`;

      return {
        id: uuidv4(),
        success: true,
        content: [{ type: 'text', text }],
      };
    } else {
      return {
        id: uuidv4(),
        success: false,
        content: [{ type: 'text', text: ` Failed to set the shape position: ${response.error}` }],
        error: response.error,
      };
    }
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Error setting the shape position: ${errMsg}` }],
      error: errMsg,
    };
  }
};

// ==================== 4. set a shape shadow ====================

export const setShapeShadowDefinition: ToolDefinition = {
  name: 'wps_ppt_set_shape_shadow',
  description: ` Set the shadow of a shape on a slide.

shadow object properties:
- enabled: Whether to show a shadow (boolean)
- color: shadow colour, such as "#000000"
- blur: blur radius (points)
- offsetX: horizontal offset (points)
- offsetY: vertical offset (points)
- opacity: Transparency (0-1)

Use for:
- "Add a shadow to this shape"
- "Set a shadow effect"`,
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
      shadow: {
        type: 'object',
        description: 'Shadow object',
        properties: {
          enabled: { type: 'boolean', description: 'Whether to show a shadow' },
          color: { type: 'string', description: 'Shadow colour' },
          blur: { type: 'number', description: 'blur radius (points)' },
          offsetX: { type: 'number', description: 'horizontal offset (points)' },
          offsetY: { type: 'number', description: 'vertical offset (points)' },
          opacity: { type: 'number', description: 'Transparency (0-1)' },
        },
      },
    },
    required: ['slideIndex', 'shapeIndex', 'shadow'],
  },
};

export const setShapeShadowHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { slideIndex, shapeIndex, shadow } = args as {
    slideIndex: number;
    shapeIndex: number;
    shadow: Record<string, unknown>;
  };

  try {
    const response = await wpsClient.executeMethod<{
      success: boolean;
      message: string;
    }>(
      'setShapeShadow',
      { slideIndex, shapeIndex, shadow },
      WpsAppType.PRESENTATION
    );

    if (response.success) {
      return {
        id: uuidv4(),
        success: true,
        content: [
          {
            type: 'text',
            text: ` Shape shadow set!\nSlide: ${slideIndex}\nShape: ${shapeIndex}`,
          },
        ],
      };
    } else {
      return {
        id: uuidv4(),
        success: false,
        content: [{ type: 'text', text: ` Failed to set the shape shadow: ${response.error}` }],
        error: response.error,
      };
    }
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Error setting the shape shadow: ${errMsg}` }],
      error: errMsg,
    };
  }
};

// ==================== 5. Set a shape gradient fill ====================

export const setShapeGradientDefinition: ToolDefinition = {
  name: 'wps_ppt_set_shape_gradient',
  description: ` Set the gradient fill of a shape on a slide.

gradient object properties:
- type: gradient type, "linear" or "radial" (circular)
- angle: gradient angle (0-360, linear only)
- stops: array of gradient stops [{color: "#FF0000", position: 0}, {color: "#0000FF", position: 1}]

Use for:
- "Add a gradient to the shape"
- "Set a gradient from red to blue"`,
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
      gradient: {
        type: 'object',
        description: 'Gradient object',
        properties: {
          type: { type: 'string', description: 'Gradient type: linear or radial', enum: ['linear', 'radial'] },
          angle: { type: 'number', description: 'Gradient angle (0-360)' },
          stops: {
            type: 'array',
            description: 'array of gradient stops ',
            items: {
              type: 'object',
              properties: {
                color: { type: 'string', description: 'Colour' },
                position: { type: 'number', description: 'Position (0-1)' },
              },
            },
          },
        },
      },
    },
    required: ['slideIndex', 'shapeIndex', 'gradient'],
  },
};

export const setShapeGradientHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { slideIndex, shapeIndex, gradient } = args as {
    slideIndex: number;
    shapeIndex: number;
    gradient: Record<string, unknown>;
  };

  try {
    const response = await wpsClient.executeMethod<{
      success: boolean;
      message: string;
    }>(
      'setShapeGradient',
      { slideIndex, shapeIndex, gradient },
      WpsAppType.PRESENTATION
    );

    if (response.success) {
      return {
        id: uuidv4(),
        success: true,
        content: [
          {
            type: 'text',
            text: ` Shape gradient set!\nSlide: ${slideIndex}\nShape: ${shapeIndex}`,
          },
        ],
      };
    } else {
      return {
        id: uuidv4(),
        success: false,
        content: [{ type: 'text', text: ` Failed to set the shape gradient: ${response.error}` }],
        error: response.error,
      };
    }
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Error setting the shape gradient: ${errMsg}` }],
      error: errMsg,
    };
  }
};

// ==================== 6. Set a shape border ====================

export const setShapeBorderDefinition: ToolDefinition = {
  name: 'wps_ppt_set_shape_border',
  description: ` Set the border style of a shape on a slide.

border object properties:
- enabled: Whether to show a border (boolean)
- color: border colour, such as "#000000"
- weight: Border weight (points)
- style: border style, such as "solid", "dash" or "dot" (dotted)

Use for:
- "Add a border to the shape"
- "Set a red dashed border"`,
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
      border: {
        type: 'object',
        description: 'Border object',
        properties: {
          enabled: { type: 'boolean', description: 'Whether to show a border' },
          color: { type: 'string', description: 'Border colour' },
          weight: { type: 'number', description: 'Border weight (points)' },
          style: { type: 'string', description: 'Border style', enum: ['solid', 'dash', 'dot', 'dash_dot', 'dash_dot_dot'] },
        },
      },
    },
    required: ['slideIndex', 'shapeIndex', 'border'],
  },
};

export const setShapeBorderHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { slideIndex, shapeIndex, border } = args as {
    slideIndex: number;
    shapeIndex: number;
    border: Record<string, unknown>;
  };

  try {
    const response = await wpsClient.executeMethod<{
      success: boolean;
      message: string;
    }>(
      'setShapeBorder',
      { slideIndex, shapeIndex, border },
      WpsAppType.PRESENTATION
    );

    if (response.success) {
      return {
        id: uuidv4(),
        success: true,
        content: [
          {
            type: 'text',
            text: ` Shape border set!\nSlide: ${slideIndex}\nShape: ${shapeIndex}`,
          },
        ],
      };
    } else {
      return {
        id: uuidv4(),
        success: false,
        content: [{ type: 'text', text: ` Failed to set the shape border: ${response.error}` }],
        error: response.error,
      };
    }
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Error setting the shape border: ${errMsg}` }],
      error: errMsg,
    };
  }
};

// ==================== 7. Set the shape transparency ====================

export const setShapeTransparencyDefinition: ToolDefinition = {
  name: 'wps_ppt_set_shape_transparency',
  description: ` Set the transparency of a shape on a slide.

Use for:
- "Make this shape semi-transparent"
- "Set the shape transparency to 50%"`,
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
      transparency: {
        type: 'number',
        description: 'Transparency (0-100): 0 is fully opaque, 100 is fully transparent',
      },
    },
    required: ['slideIndex', 'shapeIndex', 'transparency'],
  },
};

export const setShapeTransparencyHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { slideIndex, shapeIndex, transparency } = args as {
    slideIndex: number;
    shapeIndex: number;
    transparency: number;
  };

  try {
    const response = await wpsClient.executeMethod<{
      success: boolean;
      message: string;
    }>(
      'setShapeTransparency',
      { slideIndex, shapeIndex, transparency },
      WpsAppType.PRESENTATION
    );

    if (response.success) {
      return {
        id: uuidv4(),
        success: true,
        content: [
          {
            type: 'text',
            text: ` Shape transparency set!\nSlide: ${slideIndex}\nShape: ${shapeIndex}\nTransparency: ${transparency}%`,
          },
        ],
      };
    } else {
      return {
        id: uuidv4(),
        success: false,
        content: [{ type: 'text', text: ` Failed to set the shape transparency: ${response.error}` }],
        error: response.error,
      };
    }
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Error setting the shape transparency: ${errMsg}` }],
      error: errMsg,
    };
  }
};

// ==================== 8. Align several shapes ====================

export const alignShapesDefinition: ToolDefinition = {
  name: 'wps_ppt_align_shapes',
  description: ` Align several shapes on a slide.

Supported alignments:
- left: align left
- center: centre horizontally
- right: right-align
- top: align top
- middle: centre vertically
- bottom: align bottom

Use for:
- "Align these shapes to the left"
- "Centre shapes 1, 3 and 5 vertically"`,
  category: ToolCategory.PRESENTATION,
  inputSchema: {
    type: 'object',
    properties: {
      slideIndex: {
        type: 'number',
        description: 'Slide number (starting from 1)',
      },
      shapeIndices: {
        type: 'array',
        items: { type: 'number' },
        description: 'Array of shape indexes to align (starting from 1)',
      },
      alignment: {
        type: 'string',
        description: 'Alignment',
        enum: ['left', 'center', 'right', 'top', 'middle', 'bottom'],
      },
    },
    required: ['slideIndex', 'shapeIndices', 'alignment'],
  },
};

export const alignShapesHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { slideIndex, shapeIndices, alignment } = args as {
    slideIndex: number;
    shapeIndices: number[];
    alignment: string;
  };

  try {
    const response = await wpsClient.executeMethod<{
      success: boolean;
      message: string;
      count?: number;
    }>(
      'alignShapes',
      { slideIndex, shapeIndices, alignment },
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
      };

      return {
        id: uuidv4(),
        success: true,
        content: [
          {
            type: 'text',
            text: ` Shapes aligned!\nSlide: ${slideIndex}\nAlignment: ${alignName[alignment] || alignment}\nShapes: ${shapeIndices.length}`,
          },
        ],
      };
    } else {
      return {
        id: uuidv4(),
        success: false,
        content: [{ type: 'text', text: ` Failed to align the shapes: ${response.error}` }],
        error: response.error,
      };
    }
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Error aligning the shapes: ${errMsg}` }],
      error: errMsg,
    };
  }
};

// ==================== 9. distribute several shapes evenly ====================

export const distributeShapesDefinition: ToolDefinition = {
  name: 'wps_ppt_distribute_shapes',
  description: ` Distribute several shapes evenly on a slide.

Supported directions:
- horizontal: distribute horizontally
- vertical: distribute vertically

Use for:
- "Space these shapes evenly across the slide"
- "Distribute these elements evenly from top to bottom"`,
  category: ToolCategory.PRESENTATION,
  inputSchema: {
    type: 'object',
    properties: {
      slideIndex: {
        type: 'number',
        description: 'Slide number (starting from 1)',
      },
      shapeIndices: {
        type: 'array',
        items: { type: 'number' },
        description: 'Array of shape indexes to distribute (starting from 1)',
      },
      direction: {
        type: 'string',
        description: 'Direction',
        enum: ['horizontal', 'vertical'],
      },
    },
    required: ['slideIndex', 'shapeIndices', 'direction'],
  },
};

export const distributeShapesHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { slideIndex, shapeIndices, direction } = args as {
    slideIndex: number;
    shapeIndices: number[];
    direction: string;
  };

  try {
    const response = await wpsClient.executeMethod<{
      success: boolean;
      message: string;
    }>(
      'distributeShapes',
      { slideIndex, shapeIndices, direction },
      WpsAppType.PRESENTATION
    );

    if (response.success) {
      const dirName = direction === 'horizontal' ? 'horizontal' : 'vertical';

      return {
        id: uuidv4(),
        success: true,
        content: [
          {
            type: 'text',
            text: ` Shapes distributed!\nSlide: ${slideIndex}\nDirection: ${dirName}\nShapes: ${shapeIndices.length}`,
          },
        ],
      };
    } else {
      return {
        id: uuidv4(),
        success: false,
        content: [{ type: 'text', text: ` Failed to distribute the shapes: ${response.error}` }],
        error: response.error,
      };
    }
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Error distributing the shapes: ${errMsg}` }],
      error: errMsg,
    };
  }
};

// ==================== 10. group several shapes ====================

export const groupShapesDefinition: ToolDefinition = {
  name: 'wps_ppt_group_shapes',
  description: ` Group several shapes on a slide.

Use for:
- "Group these shapes together"
- "Group shapes 1, 2 and 3"`,
  category: ToolCategory.PRESENTATION,
  inputSchema: {
    type: 'object',
    properties: {
      slideIndex: {
        type: 'number',
        description: 'Slide number (starting from 1)',
      },
      shapeIndices: {
        type: 'array',
        items: { type: 'number' },
        description: 'Array of shape indexes to group (starting from 1, at least 2)',
      },
    },
    required: ['slideIndex', 'shapeIndices'],
  },
};

export const groupShapesHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { slideIndex, shapeIndices } = args as {
    slideIndex: number;
    shapeIndices: number[];
  };

  try {
    const response = await wpsClient.executeMethod<{
      success: boolean;
      message: string;
      groupIndex?: number;
    }>(
      'groupShapes',
      { slideIndex, shapeIndices },
      WpsAppType.PRESENTATION
    );

    if (response.success) {
      let text = ` Shapes grouped!\nSlide: ${slideIndex}\nShapes: ${shapeIndices.length}`;
      if (response.data?.groupIndex) {
        text += `\n Group index: ${response.data.groupIndex}`;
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
        content: [{ type: 'text', text: ` Failed to group the shapes: ${response.error}` }],
        error: response.error,
      };
    }
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Error grouping the shapes: ${errMsg}` }],
      error: errMsg,
    };
  }
};

/**
 * Export all basic shape Tools
 */
export const shapeBasicTools: RegisteredTool[] = [
  { definition: deleteShapeDefinition, handler: deleteShapeHandler },
  { definition: getShapesDefinition, handler: getShapesHandler },
  { definition: setShapePositionDefinition, handler: setShapePositionHandler },
  { definition: setShapeShadowDefinition, handler: setShapeShadowHandler },
  { definition: setShapeGradientDefinition, handler: setShapeGradientHandler },
  { definition: setShapeBorderDefinition, handler: setShapeBorderHandler },
  { definition: setShapeTransparencyDefinition, handler: setShapeTransparencyHandler },
  { definition: alignShapesDefinition, handler: alignShapesHandler },
  { definition: distributeShapesDefinition, handler: distributeShapesHandler },
  { definition: groupShapesDefinition, handler: groupShapesHandler },
];

export default shapeBasicTools;
