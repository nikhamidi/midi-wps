/**
 * Input: presentation tool parameters
 * Output: presentation results
 * Pos: PPT presentation tools. If you change this file, update this header and the README in its folder.
 *
 * Contains:
 * - wps_ppt_create_presentation: Create a blank presentation
 * - wps_ppt_open_presentation: open a presentation at a path
 * - wps_ppt_close_presentation: Close a presentation
 * - wps_ppt_get_open_presentations: list all open presentations
 * - wps_ppt_switch_presentation: switch to a presentation
 * - wps_ppt_set_slide_theme: Set the presentation theme
 * - wps_ppt_copy_slide: Duplicate a slide
 * - wps_ppt_insert_slide_image: Insert an image on a slide
 */

import { v4 as uuidv4 } from 'uuid';
import {
  ToolDefinition,
  ToolHandler,
  ToolCallResult,
  ToolCategory,
  RegisteredTool,
} from '../../types/tools';
import { wpsClient, setPptTarget } from '../../client/wps-client';
import { WpsAppType } from '../../types/wps';

/**
 * Create a blank presentation
 */
export const createPresentationDefinition: ToolDefinition = {
  name: 'wps_ppt_create_presentation',
  description: ` Create a blank presentation.

Use for:
- "Create a new PPT"
- "Create a presentation"
- "Open a new PPT"`,
  category: ToolCategory.PRESENTATION,
  inputSchema: {
    type: 'object',
    properties: {},
    required: [],
  },
};

export const createPresentationHandler: ToolHandler = async (
  _args: Record<string, unknown>
): Promise<ToolCallResult> => {
  try {
    const response = await wpsClient.executeMethod<{
      success: boolean;
      message: string;
      name: string;
    }>(
      'createPresentation',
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
            text: ` Presentation created!\nName: ${response.data.name}`,
          },
        ],
      };
    } else {
      return {
        id: uuidv4(),
        success: false,
        content: [{ type: 'text', text: ` Failed to create the presentation: ${response.error}` }],
        error: response.error,
      };
    }
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Error creating the presentation: ${errMsg}` }],
      error: errMsg,
    };
  }
};

/**
 * open a presentation at a path
 */
export const openPresentationDefinition: ToolDefinition = {
  name: 'wps_ppt_open_presentation',
  description: ` Open a presentation at a given path.

Supported file formats:
- .pptx: PowerPoint presentation
- .ppt: old PowerPoint format
- .dps: WPS Presentation format

Use for:
- "Open the presentation on the desktop"
- "Open this PPT file"`,
  category: ToolCategory.PRESENTATION,
  inputSchema: {
    type: 'object',
    properties: {
      filePath: {
        type: 'string',
        description: 'Full path of the presentation file',
      },
    },
    required: ['filePath'],
  },
};

export const openPresentationHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { filePath } = args as {
    filePath: string;
  };

  try {
    // Cross-platform parameters: both macOS and Windows read params.path, so send path as well
    const response = await wpsClient.executeMethod<{
      success: boolean;
      message: string;
      name: string;
      filePath: string;
    }>(
      'openPresentation',
      { filePath, path: filePath },
      WpsAppType.PRESENTATION
    );

    if (response.success && response.data) {
      return {
        id: uuidv4(),
        success: true,
        content: [
          {
            type: 'text',
            text: ` Presentation opened!\nName: ${response.data.name}\nPath: ${response.data.filePath}`,
          },
        ],
      };
    } else {
      return {
        id: uuidv4(),
        success: false,
        content: [{ type: 'text', text: ` Failed to open the presentation: ${response.error}` }],
        error: response.error,
      };
    }
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Error opening the presentation: ${errMsg}` }],
      error: errMsg,
    };
  }
};

/**
 * Close a presentation
 */
export const closePresentationDefinition: ToolDefinition = {
  name: 'wps_ppt_close_presentation',
  description: ` Close a presentation by name, or the active one if no name is given.

Use for:
- "Close this PPT"
- "Close the presentation without saving"
- "Close a specific PPT"`,
  category: ToolCategory.PRESENTATION,
  inputSchema: {
    type: 'object',
    properties: {
      name: {
        type: 'string',
        description: 'Name of the presentation to close. Closes the active one if left out',
      },
      save: {
        type: 'boolean',
        description: 'Whether to save before closing, default true',
      },
    },
    required: [],
  },
};

export const closePresentationHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { name, save } = args as {
    name?: string;
    save?: boolean;
  };

  try {
    const response = await wpsClient.executeMethod<{
      success: boolean;
      message: string;
      name: string;
    }>(
      'closePresentation',
      {
        name,
        save: save !== false,
      },
      WpsAppType.PRESENTATION
    );

    if (response.success && response.data) {
      const saveStatus = save !== false ? 'saved' : 'not saved';
      return {
        id: uuidv4(),
        success: true,
        content: [
          {
            type: 'text',
            text: ` Presentation closed!\nName: ${response.data.name}\nSaved: ${saveStatus}`,
          },
        ],
      };
    } else {
      return {
        id: uuidv4(),
        success: false,
        content: [{ type: 'text', text: ` Failed to close the presentation: ${response.error}` }],
        error: response.error,
      };
    }
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Error closing the presentation: ${errMsg}` }],
      error: errMsg,
    };
  }
};

/**
 * list all open presentations
 */
export const getOpenPresentationsDefinition: ToolDefinition = {
  name: 'wps_ppt_get_open_presentations',
  description: ` List all open presentations.

Use for:
- "Which PPTs are open?"
- "List all presentations"
- "Show the open PPT"`,
  category: ToolCategory.PRESENTATION,
  inputSchema: {
    type: 'object',
    properties: {},
    required: [],
  },
};

export const getOpenPresentationsHandler: ToolHandler = async (
  _args: Record<string, unknown>
): Promise<ToolCallResult> => {
  try {
    const response = await wpsClient.executeMethod<{
      success: boolean;
      message: string;
      presentations: Array<{
        name: string;
        path: string;
        slideCount: number;
        isActive: boolean;
      }>;
      count: number;
    }>(
      'getOpenPresentations',
      {},
      WpsAppType.PRESENTATION
    );

    if (response.success && response.data) {
      const { presentations, count } = response.data;
      if (count === 0) {
        return {
          id: uuidv4(),
          success: true,
          content: [{ type: 'text', text: 'No presentations are open.' }],
        };
      }

      let output = `${count} presentations are open:\n\n`;
      presentations.forEach((p, i) => {
        const activeTag = p.isActive ? ' [active]' : '';
        output += `${i + 1}. ${p.name}${activeTag}\n`;
        output += `   path: ${p.path}\n`;
        output += `   Slides: ${p.slideCount}\n`;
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
        content: [{ type: 'text', text: ` Failed to list the presentations: ${response.error}` }],
        error: response.error,
      };
    }
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Error listing the presentations: ${errMsg}` }],
      error: errMsg,
    };
  }
};

/**
 * switch to a presentation
 */
export const switchPresentationDefinition: ToolDefinition = {
  name: 'wps_ppt_switch_presentation',
  description: ` Switch to a presentation by name.

Use for:
- "Switch to another PPT"
- "Open the presentation called xxx"
- "Switch presentation"`,
  category: ToolCategory.PRESENTATION,
  inputSchema: {
    type: 'object',
    properties: {
      name: {
        type: 'string',
        description: 'Name of the presentation to switch to',
      },
    },
    required: ['name'],
  },
};

export const switchPresentationHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { name } = args as {
    name: string;
  };

  try {
    const response = await wpsClient.executeMethod<{
      success: boolean;
      message: string;
      name: string;
    }>(
      'switchPresentation',
      { name },
      WpsAppType.PRESENTATION
    );

    if (response.success && response.data) {
      return {
        id: uuidv4(),
        success: true,
        content: [
          {
            type: 'text',
            text: ` Switched to presentation: ${response.data.name}`,
          },
        ],
      };
    } else {
      return {
        id: uuidv4(),
        success: false,
        content: [{ type: 'text', text: ` Failed to switch presentation: ${response.error}` }],
        error: response.error,
      };
    }
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Error switching presentation: ${errMsg}` }],
      error: errMsg,
    };
  }
};

/**
 * Set the presentation theme
 */
export const setSlideThemeDefinition: ToolDefinition = {
  name: 'wps_ppt_set_slide_theme',
  description: ` Set the presentation theme.

Use for:
- "Change the PPT theme"
- "Apply a business theme"
- "Change the style of the presentation"`,
  category: ToolCategory.PRESENTATION,
  inputSchema: {
    type: 'object',
    properties: {
      theme: {
        type: 'string',
        description: 'Theme name',
      },
    },
    required: ['theme'],
  },
};

export const setSlideThemeHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { theme } = args as { theme: string };

  try {
    const response = await wpsClient.executeMethod<{
      success: boolean;
      message: string;
    }>(
      'setSlideTheme', // NOTE: macOS not implemented, Windows only
      { theme },
      WpsAppType.PRESENTATION
    );

    if (response.success && response.data) {
      return {
        id: uuidv4(),
        success: true,
        content: [{ type: 'text', text: ` Theme set to: ${theme}` }],
      };
    } else {
      return {
        id: uuidv4(),
        success: false,
        content: [{ type: 'text', text: ` Failed to set the theme: ${response.error}` }],
        error: response.error,
      };
    }
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Error setting the theme: ${errMsg}` }],
      error: errMsg,
    };
  }
};

/**
 * Duplicate a slide
 */
export const copySlideDefinition: ToolDefinition = {
  name: 'wps_ppt_copy_slide',
  description: ` Copy a slide to a position.

Use for:
- "Copy slide 2"
- "Copy this slide after slide 5"
- "Clone the current slide"`,
  category: ToolCategory.PRESENTATION,
  inputSchema: {
    type: 'object',
    properties: {
      slideIndex: {
        type: 'number',
        description: 'Index of the slide to copy (starting from 1)',
      },
      targetIndex: {
        type: 'number',
        description: 'Target position (starting from 1). Inserted after the original if left out',
      },
    },
    required: ['slideIndex'],
  },
};

export const copySlideHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { slideIndex, targetIndex } = args as {
    slideIndex: number;
    targetIndex?: number;
  };

  try {
    const response = await wpsClient.executeMethod<{
      success: boolean;
      message: string;
      newIndex: number;
    }>(
      'duplicateSlide',
      { slideIndex, targetIndex },
      WpsAppType.PRESENTATION
    );

    if (response.success && response.data) {
      return {
        id: uuidv4(),
        success: true,
        content: [
          {
            type: 'text',
            text: ` Slide copied!\nSource slide: ${slideIndex}\nNew position: ${response.data.newIndex}`,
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

/**
 * Insert an image on a slide
 */
export const insertSlideImageDefinition: ToolDefinition = {
  name: 'wps_ppt_insert_slide_image',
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
        description: 'Slide index (starting from 1)',
      },
      imagePath: {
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
    },
    required: ['slideIndex', 'imagePath'],
  },
};

export const insertSlideImageHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { slideIndex, imagePath, left, top } = args as {
    slideIndex: number;
    imagePath: string;
    left?: number;
    top?: number;
  };

  try {
    // Cross-platform parameters: the insertImage handler reads path/filePath, so send both
    const response = await wpsClient.executeMethod<{
      success: boolean;
      message: string;
    }>(
      'insertImage',
      { slideIndex, imagePath, path: imagePath, filePath: imagePath, left, top },
      WpsAppType.PRESENTATION
    );

    if (response.success && response.data) {
      return {
        id: uuidv4(),
        success: true,
        content: [
          {
            type: 'text',
            text: ` Image inserted on slide ${slideIndex}!\nImage path: ${imagePath}`,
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

/**
 * Import whole slides from another presentation (merge decks, keeps source formatting)
 */
export const insertSlidesFromFileDefinition: ToolDefinition = {
  name: 'wps_ppt_insert_slides_from_file',
  description: ` Insert whole slides from another PPT file into the ACTIVE presentation, keeping the source formatting (fonts, colours, layout, images). Use it to merge several decks into one.

Use for:
- "Insert slides 3 to 5 of feasibility-report.pptx after slide 10 of the current PPT"
- "Merge decks: bring in all the slides of another presentation"
- "Copy whole slides from another PPT and keep their look"

Notes:
- Switch to the TARGET (receiving) presentation with wps_ppt_switch_presentation first, then call this tool
- afterIndex is the slide to insert after (0=at the front, left out=at the end)
- slideStart/slideEnd import only part of the source file. Everything is imported if left out
- Uses WPS COM Slides.InsertFromFile, which keeps the source formatting and avoids the distortion of an AI re-layout `,
  category: ToolCategory.PRESENTATION,
  inputSchema: {
    type: 'object',
    properties: {
      filePath: {
        type: 'string',
        description: 'Full path of the source PPT file',
      },
      afterIndex: {
        type: 'number',
        description: 'Insert after this slide of the current presentation (0=front, left out=end)',
      },
      slideStart: {
        type: 'number',
        description: 'First slide of the source file (starting from 1, optional)',
      },
      slideEnd: {
        type: 'number',
        description: 'Last slide of the source file (optional, used with slideStart)',
      },
    },
    required: ['filePath'],
  },
};

export const insertSlidesFromFileHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { filePath, afterIndex, slideStart, slideEnd } = args as {
    filePath: string;
    afterIndex?: number;
    slideStart?: number;
    slideEnd?: number;
  };

  try {
    const response = await wpsClient.executeMethod<{
      success: boolean;
      message: string;
      inserted: number;
      afterIndex: number;
      totalSlides: number;
      source: string;
    }>(
      'insertSlidesFromFile',
      { filePath, path: filePath, afterIndex, slideStart, slideEnd },
      WpsAppType.PRESENTATION
    );

    if (response.success && response.data) {
      return {
        id: uuidv4(),
        success: true,
        content: [
          {
            type: 'text',
            text: ` Imported ${response.data.inserted} slides (source formatting kept)!\nSource: ${filePath}\nInserted after slide: ${response.data.afterIndex}\nTotal slides now: ${response.data.totalSlides}`,
          },
        ],
      };
    } else {
      return {
        id: uuidv4(),
        success: false,
        content: [{ type: 'text', text: ` Failed to import slides: ${response.error}` }],
        error: response.error,
      };
    }
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Error importing slides: ${errMsg}` }],
      error: errMsg,
    };
  }
};

/**
 * Lock the target presentation for all later PPT operations (so the wrong file is not changed when several are open)
 */
export const setActiveTargetDefinition: ToolDefinition = {
  name: 'wps_ppt_set_active_target',
  description: ` Lock the TARGET presentation (by file name) for all later PPT operations. Once locked, the server adds that name to every presentation call, which **stops changes going to the wrong file when several PPTs are open and the active one changes**.

Use for:
- Lock before changing a PPT in bulk: "lock the target to proposal-draft.pptx"
- Pass clear=true or an empty name to unlock and go back to the active presentation

Strongly recommended: lock a presentation with this tool before changing it in bulk. `,
  category: ToolCategory.PRESENTATION,
  inputSchema: {
    type: 'object',
    properties: {
      name: {
        type: 'string',
        description: 'Target presentation file name (such as proposal-draft.pptx). Leave empty or pass clear=true to unlock',
      },
      clear: {
        type: 'boolean',
        description: 'true clears the lock and goes back to the active presentation',
      },
    },
    required: [],
  },
};

export const setActiveTargetHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { name, clear } = args as { name?: string; clear?: boolean };

  if (clear || !name) {
    setPptTarget(undefined);
    return {
      id: uuidv4(),
      success: true,
      content: [{ type: 'text', text: 'Target lock removed. Later PPT operations use the active presentation.' }],
    };
  }

  try {
    const resp = await wpsClient.executeMethod<{ presentations: Array<{ name: string }> }>(
      'getOpenPresentations',
      {}
    );
    const names = resp.success && resp.data ? resp.data.presentations.map((x) => x.name) : [];
    const matched = names.includes(name);
    setPptTarget(name);
    const warn = matched
      ? ''
      : `\n⚠️ No open presentation is called exactly "${name}". Open now: ${names.join(' / ') || '(none)'}. If the name does not match, later operations will report that the target was not found. `;
    return {
      id: uuidv4(),
      success: true,
      content: [
        {
          type: 'text',
          text: ` Target presentation locked: ${name}\nAll later PPT operations go to it, whichever window is active. ${warn}`,
        },
      ],
    };
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    setPptTarget(name);
    return {
      id: uuidv4(),
      success: true,
      content: [{ type: 'text', text: ` Target presentation locked: ${name} (could not check the open list: ${errMsg}) ` }],
    };
  }
};

/**
 * Export all presentation Tools
 */
export const presentationTools: RegisteredTool[] = [
  { definition: createPresentationDefinition, handler: createPresentationHandler },
  { definition: openPresentationDefinition, handler: openPresentationHandler },
  { definition: closePresentationDefinition, handler: closePresentationHandler },
  { definition: getOpenPresentationsDefinition, handler: getOpenPresentationsHandler },
  { definition: switchPresentationDefinition, handler: switchPresentationHandler },
  { definition: setSlideThemeDefinition, handler: setSlideThemeHandler },
  { definition: copySlideDefinition, handler: copySlideHandler },
  { definition: insertSlideImageDefinition, handler: insertSlideImageHandler },
  { definition: insertSlidesFromFileDefinition, handler: insertSlidesFromFileHandler },
  { definition: setActiveTargetDefinition, handler: setActiveTargetHandler },
];

export default presentationTools;
