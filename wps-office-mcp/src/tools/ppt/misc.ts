/**
 * Input: PPT miscellaneous parameters (master, 3D, hyperlinks, search, slide show)
 * Output: miscellaneous results
 * Pos: PPT miscellaneous tools. If you change this file, update this header and the README in its folder.
 * PPT miscellaneous tools - master, 3D, hyperlinks, search and slide show
 *
 * Contains:
 * - wps_ppt_get_slide_master: Get the slide master
 * - wps_ppt_set_master_background: Set the master background
 * - wps_ppt_add_master_element: add a master element
 * - wps_ppt_set_3d_rotation: set the 3D rotation
 * - wps_ppt_set_3d_depth: set the 3D depth
 * - wps_ppt_set_3d_material: set the 3D material
 * - wps_ppt_create_3d_text: create 3D text
 * - wps_ppt_add_ppt_hyperlink: Add a hyperlink
 * - wps_ppt_remove_ppt_hyperlink: Remove a hyperlink
 * - wps_ppt_find_ppt_text: search for text
 * - wps_ppt_replace_ppt_text: Replace text
 * - wps_ppt_start_slide_show: Start the slide show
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

// ==================== Slide master ====================

/**
 * Get the slide master
 * Get the master layouts of the current presentation
 */
export const getSlideMasterDefinition: ToolDefinition = {
  name: 'wps_ppt_get_slide_master',
  description: ` Get the slide master of the current presentation.

Returns the layouts, background and elements of the master.

Use for:
- "Show the slide master information"
- "Get the master layouts"
- "Which elements are on the master?"`,
  category: ToolCategory.PRESENTATION,
  inputSchema: {
    type: 'object',
    properties: {},
    required: [],
  },
};

export const getSlideMasterHandler: ToolHandler = async (
  _args: Record<string, unknown>
): Promise<ToolCallResult> => {
  try {
    const response = await wpsClient.executeMethod<{
      success: boolean;
      message: string;
      master: Record<string, unknown>;
    }>(
      'getSlideMaster',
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
            text: ` Slide master information:\n${JSON.stringify(response.data.master, null, 2)}`,
          },
        ],
      };
    } else {
      return {
        id: uuidv4(),
        success: false,
        content: [{ type: 'text', text: ` Failed to get the slide master: ${response.error}` }],
        error: response.error,
      };
    }
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Error getting the slide master: ${errMsg}` }],
      error: errMsg,
    };
  }
};

/**
 * Set the master background
 * Change the background of the master
 */
export const setMasterBackgroundDefinition: ToolDefinition = {
  name: 'wps_ppt_set_master_background',
  description: ` Set the slide master background.

Supports solid colour, gradient, image and other types.

Use for:
- "Make the master background blue"
- "Set a gradient on the master background"
- "Change the master background image"`,
  category: ToolCategory.PRESENTATION,
  inputSchema: {
    type: 'object',
    properties: {
      background: {
        type: 'object',
        description: 'Background object, supports {type:"solid",color:"#xxx"}, {type:"gradient",colors:[...]}, {type:"image",path:"..."}',
      },
    },
    required: ['background'],
  },
};

export const setMasterBackgroundHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { background } = args as {
    background: Record<string, unknown>;
  };

  try {
    const response = await wpsClient.executeMethod<{
      success: boolean;
      message: string;
    }>(
      'setMasterBackground',
      { background },
      WpsAppType.PRESENTATION
    );

    if (response.success) {
      return {
        id: uuidv4(),
        success: true,
        content: [
          {
            type: 'text',
            text: ` Master background set!\nBackground type: ${(background as Record<string, unknown>).type || 'custom'}`,
          },
        ],
      };
    } else {
      return {
        id: uuidv4(),
        success: false,
        content: [{ type: 'text', text: ` Failed to set the master background: ${response.error}` }],
        error: response.error,
      };
    }
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Error setting the master background: ${errMsg}` }],
      error: errMsg,
    };
  }
};

/**
 * add a master element
 * Add an element to the master (text box, shape, image and more)
 */
export const addMasterElementDefinition: ToolDefinition = {
  name: 'wps_ppt_add_master_element',
  description: ` Add an element to the slide master.

Supports text boxes, shapes, images, logos and other master elements.

Use for:
- "Add the company logo to the master: Logo"
- "Add a footer to the master"
- "Add a watermark to the master"`,
  category: ToolCategory.PRESENTATION,
  inputSchema: {
    type: 'object',
    properties: {
      element: {
        type: 'object',
        description: 'Element object, such as {type:"textbox",text:"...",left:0,top:0,width:100,height:50} or {type:"image",path:"...",left:0,top:0}',
      },
    },
    required: ['element'],
  },
};

export const addMasterElementHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { element } = args as {
    element: Record<string, unknown>;
  };

  try {
    const response = await wpsClient.executeMethod<{
      success: boolean;
      message: string;
      elementId?: number;
    }>(
      'addMasterElement',
      { element },
      WpsAppType.PRESENTATION
    );

    if (response.success && response.data) {
      return {
        id: uuidv4(),
        success: true,
        content: [
          {
            type: 'text',
            text: ` Master element added!\nElement type: ${(element as Record<string, unknown>).type || 'unknown'}${response.data.elementId ? `\nElement ID: ${response.data.elementId}` : ''}`,
          },
        ],
      };
    } else {
      return {
        id: uuidv4(),
        success: false,
        content: [{ type: 'text', text: ` Failed to add the master element: ${response.error}` }],
        error: response.error,
      };
    }
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Error adding the master element: ${errMsg}` }],
      error: errMsg,
    };
  }
};

// ==================== 3D operations ====================

/**
 * set the 3D rotation
 * Set the 3D rotation of a shape
 */
export const set3DRotationDefinition: ToolDefinition = {
  name: 'wps_ppt_set_3d_rotation',
  description: ` Set the 3D rotation of a shape on a slide.

Creates a 3D perspective by rotating around the X, Y and Z axes.

Use for:
- "Add a 3D rotation to the shape"
- "Set a 3D perspective angle"
- "Give the shape some depth"`,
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
      rotation: {
        type: 'object',
        description: 'Rotation object, such as {rotX:30,rotY:45,rotZ:0,perspective:50}',
      },
    },
    required: ['slideIndex', 'shapeIndex', 'rotation'],
  },
};

export const set3DRotationHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { slideIndex, shapeIndex, rotation } = args as {
    slideIndex: number;
    shapeIndex: number;
    rotation: Record<string, unknown>;
  };

  try {
    const response = await wpsClient.executeMethod<{
      success: boolean;
      message: string;
    }>(
      'set3DRotation',
      { slideIndex, shapeIndex, rotation },
      WpsAppType.PRESENTATION
    );

    if (response.success) {
      return {
        id: uuidv4(),
        success: true,
        content: [
          {
            type: 'text',
            text: `3D rotation set!\nSlide: ${slideIndex}\nShape: ${shapeIndex}\nRotation: ${JSON.stringify(rotation)}`,
          },
        ],
      };
    } else {
      return {
        id: uuidv4(),
        success: false,
        content: [{ type: 'text', text: ` Failed to set the 3D rotation: ${response.error}` }],
        error: response.error,
      };
    }
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Error setting the 3D rotation: ${errMsg}` }],
      error: errMsg,
    };
  }
};

/**
 * set the 3D depth
 * Set the 3D extrusion depth of a shape
 */
export const set3DDepthDefinition: ToolDefinition = {
  name: 'wps_ppt_set_3d_depth',
  description: ` Set the 3D extrusion depth of a shape on a slide.

A depth value makes the shape look extruded.

Use for:
- "Add 3D depth to the shape"
- "Set the 3D thickness"
- "Increase the shape depth"`,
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
      depth: {
        type: 'number',
        description: 'Extrusion depth (points), such as 20, 50, 100',
      },
    },
    required: ['slideIndex', 'shapeIndex', 'depth'],
  },
};

export const set3DDepthHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { slideIndex, shapeIndex, depth } = args as {
    slideIndex: number;
    shapeIndex: number;
    depth: number;
  };

  try {
    const response = await wpsClient.executeMethod<{
      success: boolean;
      message: string;
    }>(
      'set3DDepth',
      { slideIndex, shapeIndex, depth },
      WpsAppType.PRESENTATION
    );

    if (response.success) {
      return {
        id: uuidv4(),
        success: true,
        content: [
          {
            type: 'text',
            text: `3D depth set!\nSlide: ${slideIndex}\nShape: ${shapeIndex}\nDepth: ${depth} pt `,
          },
        ],
      };
    } else {
      return {
        id: uuidv4(),
        success: false,
        content: [{ type: 'text', text: ` Failed to set the 3D depth: ${response.error}` }],
        error: response.error,
      };
    }
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Error setting the 3D depth: ${errMsg}` }],
      error: errMsg,
    };
  }
};

/**
 * set the 3D material
 * Set the 3D material of a shape
 */
export const set3DMaterialDefinition: ToolDefinition = {
  name: 'wps_ppt_set_3d_material',
  description: ` Set the 3D material of a shape on a slide.

Supported materials:
- matte: matte
- plastic: plastic
- metal: metal
- wireframe: wireframe
- soft_edge: soft edge
- flat: flat
- dark_edge: dark edge

Use for:
- "Give the shape a metal material"
- "Make it look like plastic"
- "Use a matte effect"`,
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
      material: {
        type: 'string',
        description: 'Material: matte, plastic, metal, wireframe, soft_edge, flat, dark_edge (dark edges)',
      },
    },
    required: ['slideIndex', 'shapeIndex', 'material'],
  },
};

export const set3DMaterialHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { slideIndex, shapeIndex, material } = args as {
    slideIndex: number;
    shapeIndex: number;
    material: string;
  };

  try {
    const response = await wpsClient.executeMethod<{
      success: boolean;
      message: string;
    }>(
      'set3DMaterial',
      { slideIndex, shapeIndex, material },
      WpsAppType.PRESENTATION
    );

    if (response.success) {
      const materialName: Record<string, string> = {
        matte: 'matte',
        plastic: 'plastic',
        metal: 'metal',
        wireframe: 'wireframe',
        soft_edge: 'soft edge',
        flat: 'flat',
        dark_edge: 'dark edge',
      };

      return {
        id: uuidv4(),
        success: true,
        content: [
          {
            type: 'text',
            text: `3D material set!\nSlide: ${slideIndex}\nShape: ${shapeIndex}\nMaterial: ${materialName[material] || material}`,
          },
        ],
      };
    } else {
      return {
        id: uuidv4(),
        success: false,
        content: [{ type: 'text', text: ` Failed to set the 3D material: ${response.error}` }],
        error: response.error,
      };
    }
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Error setting the 3D material: ${errMsg}` }],
      error: errMsg,
    };
  }
};

/**
 * create 3D text
 * Create text with a 3D effect on a slide
 */
export const create3DTextDefinition: ToolDefinition = {
  name: 'wps_ppt_create_3d_text',
  description: ` Create text with a 3D effect on a slide.

Takes the text and optional 3D style settings.

Use for:
- "Create a 3D title"
- "Add a 3D text effect"
- "Make some eye-catching 3D text"`,
  category: ToolCategory.PRESENTATION,
  inputSchema: {
    type: 'object',
    properties: {
      slideIndex: {
        type: 'number',
        description: 'Slide number (starting from 1)',
      },
      text: {
        type: 'string',
        description: 'Text',
      },
      style: {
        type: 'object',
        description: 'Optional 3D style settings, such as {depth:30,material:"metal",color:"#FFD700",fontSize:48,rotation:{rotX:20,rotY:30}}',
      },
    },
    required: ['slideIndex', 'text'],
  },
};

export const create3DTextHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { slideIndex, text, style } = args as {
    slideIndex: number;
    text: string;
    style?: Record<string, unknown>;
  };

  try {
    const response = await wpsClient.executeMethod<{
      success: boolean;
      message: string;
      shapeId?: number;
    }>(
      'create3DText',
      { slideIndex, text, style: style || {} },
      WpsAppType.PRESENTATION
    );

    if (response.success && response.data) {
      return {
        id: uuidv4(),
        success: true,
        content: [
          {
            type: 'text',
            text: `3D text created!\nSlide: ${slideIndex}\nText: "${text}"${response.data.shapeId ? `\nShape ID: ${response.data.shapeId}` : ''}`,
          },
        ],
      };
    } else {
      return {
        id: uuidv4(),
        success: false,
        content: [{ type: 'text', text: ` Failed to create the 3D text: ${response.error}` }],
        error: response.error,
      };
    }
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Error creating the 3D text: ${errMsg}` }],
      error: errMsg,
    };
  }
};

// ==================== Hyperlinks ====================

/**
 * Add a hyperlink
 * Add a hyperlink to a shape
 */
export const addPptHyperlinkDefinition: ToolDefinition = {
  name: 'wps_ppt_add_ppt_hyperlink',
  description: ` Add a hyperlink to a shape on a slide.

Supports web links, email links and jumps within the presentation.

Use for:
- "Add a link to the button"
- "Open a web page on click"
- "Add an email link"`,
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
      url: {
        type: 'string',
        description: 'Hyperlink address, such as "https://example.com" or "mailto:test@example.com"',
      },
    },
    required: ['slideIndex', 'shapeIndex', 'url'],
  },
};

export const addPptHyperlinkHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { slideIndex, shapeIndex, url } = args as {
    slideIndex: number;
    shapeIndex: number;
    url: string;
  };

  try {
    const response = await wpsClient.executeMethod<{
      success: boolean;
      message: string;
    }>(
      'addPptHyperlink',
      { slideIndex, shapeIndex, url },
      WpsAppType.PRESENTATION
    );

    if (response.success) {
      return {
        id: uuidv4(),
        success: true,
        content: [
          {
            type: 'text',
            text: ` Hyperlink added!\nSlide: ${slideIndex}\nShape: ${shapeIndex}\nLink: ${url}`,
          },
        ],
      };
    } else {
      return {
        id: uuidv4(),
        success: false,
        content: [{ type: 'text', text: ` Failed to add the hyperlink: ${response.error}` }],
        error: response.error,
      };
    }
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Error adding the hyperlink: ${errMsg}` }],
      error: errMsg,
    };
  }
};

/**
 * Remove a hyperlink
 * Remove the hyperlink from a shape
 */
export const removePptHyperlinkDefinition: ToolDefinition = {
  name: 'wps_ppt_remove_ppt_hyperlink',
  description: ` Remove a hyperlink from a shape on a slide.

Use for:
- "Delete the link on the button"
- "Remove a hyperlink"
- "Remove the link"`,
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

export const removePptHyperlinkHandler: ToolHandler = async (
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
      'removePptHyperlink',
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
            text: ` Hyperlink removed!\nSlide: ${slideIndex}\nShape: ${shapeIndex}`,
          },
        ],
      };
    } else {
      return {
        id: uuidv4(),
        success: false,
        content: [{ type: 'text', text: ` Failed to remove the hyperlink: ${response.error}` }],
        error: response.error,
      };
    }
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Error removing the hyperlink: ${errMsg}` }],
      error: errMsg,
    };
  }
};

// ==================== Search ====================

/**
 * search for text
 * Search for text in the presentation
 */
export const findPptTextDefinition: ToolDefinition = {
  name: 'wps_ppt_find_ppt_text',
  description: ` Search for text in the presentation.

Returns the slide number and shape of each match.

Use for:
- "Search for some text in the PPT"
- "Find the slides that contain a keyword"
- "Find every place that mentions xxx"`,
  category: ToolCategory.PRESENTATION,
  inputSchema: {
    type: 'object',
    properties: {
      text: {
        type: 'string',
        description: 'Text to search for',
      },
    },
    required: ['text'],
  },
};

export const findPptTextHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { text } = args as {
    text: string;
  };

  try {
    const response = await wpsClient.executeMethod<{
      success: boolean;
      message: string;
      results: Array<{
        slideIndex: number;
        shapeIndex: number;
        text: string;
      }>;
      count: number;
    }>(
      'findPptText',
      { text },
      WpsAppType.PRESENTATION
    );

    if (response.success && response.data) {
      const result = response.data;
      if (result.count === 0) {
        return {
          id: uuidv4(),
          success: true,
          content: [
            {
              type: 'text',
              text: ` Nothing found that contains "${text}". `,
            },
          ],
        };
      }

      let output = ` Search done! ${result.count} matches:\n`;
      result.results.forEach((r, i) => {
        output += `${i + 1}. Slide ${r.slideIndex}, shape ${r.shapeIndex}: "${r.text}"\n`;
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
        content: [{ type: 'text', text: ` Text search failed: ${response.error}` }],
        error: response.error,
      };
    }
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Text search error: ${errMsg}` }],
      error: errMsg,
    };
  }
};

/**
 * Replace text
 * Find and replace text in the presentation
 */
export const replacePptTextDefinition: ToolDefinition = {
  name: 'wps_ppt_replace_ppt_text',
  description: ` Find and replace text in the presentation.

Replaces every match.

Use for:
- "Replace every A in the PPT with B"
- "Replace the company name everywhere"
- "Change the title on every slide"`,
  category: ToolCategory.PRESENTATION,
  inputSchema: {
    type: 'object',
    properties: {
      find: {
        type: 'string',
        description: 'Text to find',
      },
      replace: {
        type: 'string',
        description: 'Replacement text',
      },
    },
    required: ['find', 'replace'],
  },
};

export const replacePptTextHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { find, replace } = args as {
    find: string;
    replace: string;
  };

  try {
    const response = await wpsClient.executeMethod<{
      success: boolean;
      message: string;
      count: number;
    }>(
      'replacePptText',
      { find, replace },
      WpsAppType.PRESENTATION
    );

    if (response.success && response.data) {
      return {
        id: uuidv4(),
        success: true,
        content: [
          {
            type: 'text',
            text: ` Text replaced!\nFind: "${find}"\nReplace with: "${replace}"\nReplacements: ${response.data.count}`,
          },
        ],
      };
    } else {
      return {
        id: uuidv4(),
        success: false,
        content: [{ type: 'text', text: ` Failed to replace text: ${response.error}` }],
        error: response.error,
      };
    }
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Error replacing text: ${errMsg}` }],
      error: errMsg,
    };
  }
};

// ==================== Slide show ====================

/**
 * Start the slide show
 * Start the slide show from a slide
 */
export const startSlideShowDefinition: ToolDefinition = {
  name: 'wps_ppt_start_slide_show',
  description: ` Start the slide show.

Can start from a given slide, default slide 1.

Use for:
- "Play the slides"
- "Start presenting from slide 3"
- "Start the PPT slide show"`,
  category: ToolCategory.PRESENTATION,
  inputSchema: {
    type: 'object',
    properties: {
      fromSlide: {
        type: 'number',
        description: 'Slide to start from (starting from 1), default 1',
      },
    },
    required: [],
  },
};

export const startSlideShowHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { fromSlide } = args as {
    fromSlide?: number;
  };

  try {
    const response = await wpsClient.executeMethod<{
      success: boolean;
      message: string;
    }>(
      'startSlideShow',
      { fromSlide: fromSlide || 1 },
      WpsAppType.PRESENTATION
    );

    if (response.success) {
      return {
        id: uuidv4(),
        success: true,
        content: [
          {
            type: 'text',
            text: ` Slide show started!\nFirst slide: ${fromSlide || 1}`,
          },
        ],
      };
    } else {
      return {
        id: uuidv4(),
        success: false,
        content: [{ type: 'text', text: ` Failed to start the slide show: ${response.error}` }],
        error: response.error,
      };
    }
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Error starting the slide show: ${errMsg}` }],
      error: errMsg,
    };
  }
};

/**
 * Export all miscellaneous Tools
 */
export const miscTools: RegisteredTool[] = [
  // Slide master
  { definition: getSlideMasterDefinition, handler: getSlideMasterHandler },
  { definition: setMasterBackgroundDefinition, handler: setMasterBackgroundHandler },
  { definition: addMasterElementDefinition, handler: addMasterElementHandler },
  // 3D operations
  { definition: set3DRotationDefinition, handler: set3DRotationHandler },
  { definition: set3DDepthDefinition, handler: set3DDepthHandler },
  { definition: set3DMaterialDefinition, handler: set3DMaterialHandler },
  { definition: create3DTextDefinition, handler: create3DTextHandler },
  // Hyperlinks
  { definition: addPptHyperlinkDefinition, handler: addPptHyperlinkHandler },
  { definition: removePptHyperlinkDefinition, handler: removePptHyperlinkHandler },
  // Search
  { definition: findPptTextDefinition, handler: findPptTextHandler },
  { definition: replacePptTextDefinition, handler: replacePptTextHandler },
  // Slide show
  { definition: startSlideShowDefinition, handler: startSlideShowHandler },
];

export default miscTools;
