/**
 * Input: PPT advanced design parameters
 * Output: advanced design results
 * Pos: PPT advanced design tools. If you change this file, update this header and the README in its folder.
 * PPT advanced design tools
 * Handles colour schemes, automatic beautification, KPI cards and decorations
 *
 * Contains:
 * - wps_ppt_apply_color_scheme: apply a colour scheme
 * - wps_ppt_auto_beautify_slide: beautify one slide automatically
 * - wps_ppt_beautify_all_slides: Beautify all slides
 * - wps_ppt_create_kpi_cards: create KPI cards
 * - wps_ppt_create_styled_table: create a styled table
 * - wps_ppt_add_title_decoration: add a title decoration
 * - wps_ppt_add_page_indicator: Add a page indicator
 * - wps_ppt_set_background_gradient: Set a gradient background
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
 * apply a colour scheme
 * Apply one colour scheme to a slide or the whole presentation
 */
export const applyColorSchemeDefinition: ToolDefinition = {
  name: 'wps_ppt_apply_color_scheme',
  description: ` Apply one colour scheme to slides.

Supported colour schemes:
- ocean: ocean blue (primary #0078D4)
- forest: forest green (primary #107C10)
- sunset: sunset orange (primary #FF8C00)
- lavender: lavender purple (primary #7B68EE)
- corporate: corporate blue-grey (primary #2B579A)
- warm: warm tones (primary #E74C3C)
- cool: cool tones (primary #3498DB)
- monochrome: black, white and grey

Use for:
- "Change the PPT to an ocean blue colour scheme"
- "Use a corporate colour scheme"
- "Make the colours consistent on all slides"`,
  category: ToolCategory.PRESENTATION,
  inputSchema: {
    type: 'object',
    properties: {
      slideIndex: {
        type: 'number',
        description: 'Slide number (starting from 1). Applies to all slides if left out',
      },
      scheme: {
        type: 'string',
        description: 'Colour scheme name',
      },
    },
    required: ['scheme'],
  },
};

export const applyColorSchemeHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { slideIndex, scheme } = args as {
    slideIndex?: number;
    scheme: string;
  };

  try {
    const response = await wpsClient.executeMethod<{
      success: boolean;
      message: string;
      appliedSlides: number;
    }>(
      'applyColorScheme',
      { slideIndex, scheme },
      WpsAppType.PRESENTATION
    );

    if (response.success && response.data) {
      const schemeNames: Record<string, string> = {
        ocean: 'ocean blue',
        forest: 'forest green',
        sunset: 'sunset orange',
        lavender: 'lavender purple',
        corporate: 'corporate blue-grey',
        warm: 'warm tones',
        cool: 'cool tones',
        monochrome: 'black, white and grey',
      };

      return {
        id: uuidv4(),
        success: true,
        content: [
          {
            type: 'text',
            text: ` Colour scheme applied!\nScheme: ${schemeNames[scheme] || scheme}\nScope: ${slideIndex ? `slide ${slideIndex}` : 'all slides'}\nSlides changed: ${response.data.appliedSlides}`,
          },
        ],
      };
    } else {
      return {
        id: uuidv4(),
        success: false,
        content: [{ type: 'text', text: ` Failed to apply the colour scheme: ${response.error}` }],
        error: response.error,
      };
    }
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Error applying the colour scheme: ${errMsg}` }],
      error: errMsg,
    };
  }
};

/**
 * beautify one slide automatically
 * Analyse and improve the layout, fonts, spacing and colours of one slide
 */
export const autoBeautifySlideDefinition: ToolDefinition = {
  name: 'wps_ppt_auto_beautify_slide',
  description: ` Automatically beautify one slide.

Analyses the slide content and makes these improvements:
- Uses one font style
- Improves spacing and alignment
- Adjusts text size and line spacing
- Applies matching colours
- Adjusts the layout of shapes and images

Use for:
- "Automatically beautify slide 3"
- "Improve the layout of this slide"
- "Beautify the current slide in one step"`,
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

export const autoBeautifySlideHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { slideIndex } = args as {
    slideIndex: number;
  };

  try {
    const response = await wpsClient.executeMethod<{
      success: boolean;
      message: string;
      operations: Array<{
        operation: string;
        count: number;
        details?: string;
      }>;
    }>(
      'autoBeautifySlide',
      { slideIndex },
      WpsAppType.PRESENTATION
    );

    if (response.success && response.data) {
      let output = ` Slide beautified!\nSlide: ${slideIndex}\n\nChanges:\n`;

      const opNames: Record<string, string> = {
        unify_font: 'Use one font',
        optimize_spacing: 'spacing improved',
        align_elements: 'elements aligned',
        adjust_colors: 'colours adjusted',
        fix_layout: 'layout corrected',
        adjust_text_size: 'text size adjusted',
      };

      response.data.operations.forEach((op) => {
        output += `- ${opNames[op.operation] || op.operation}: ${op.count} elements processed ${op.details ? ` (${op.details})` : ''}\n`;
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
        content: [{ type: 'text', text: ` Automatic beautification failed: ${response.error}` }],
        error: response.error,
      };
    }
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Automatic beautification error: ${errMsg}` }],
      error: errMsg,
    };
  }
};

/**
 * Beautify all slides
 * Apply one style to every slide in the presentation
 */
export const beautifyAllSlidesDefinition: ToolDefinition = {
  name: 'wps_ppt_beautify_all_slides',
  description: ` Beautify every slide in the presentation.

Supported styles:
- business: business (calm, professional)
- tech: tech (modern, clean)
- creative: creative (lively, colourful)
- minimal: minimal (spacious, restrained)
- academic: academic (rigorous, formal)

Use for:
- "Beautify the whole PPT"
- "Beautify all slides in a tech style"
- "Improve the whole presentation in one step"`,
  category: ToolCategory.PRESENTATION,
  inputSchema: {
    type: 'object',
    properties: {
      style: {
        type: 'string',
        description: 'Style, default business',
      },
    },
    required: [],
  },
};

export const beautifyAllSlidesHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { style } = args as {
    style?: string;
  };

  try {
    const response = await wpsClient.executeMethod<{
      success: boolean;
      message: string;
      slideCount: number;
      style: string;
    }>(
      'beautifyAllSlides',
      { style: style || 'business' },
      WpsAppType.PRESENTATION
    );

    if (response.success && response.data) {
      const styleNames: Record<string, string> = {
        business: 'business',
        tech: 'tech',
        creative: 'creative',
        minimal: 'minimal',
        academic: 'academic',
      };

      return {
        id: uuidv4(),
        success: true,
        content: [
          {
            type: 'text',
            text: ` All slides beautified!\nStyle: ${styleNames[response.data.style] || response.data.style}\nSlides: ${response.data.slideCount}`,
          },
        ],
      };
    } else {
      return {
        id: uuidv4(),
        success: false,
        content: [{ type: 'text', text: ` Batch beautification failed: ${response.error}` }],
        error: response.error,
      };
    }
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Batch beautification error: ${errMsg}` }],
      error: errMsg,
    };
  }
};

/**
 * create KPI cards
 * Create metric cards on a slide, good for key performance data
 */
export const createKpiCardsDefinition: ToolDefinition = {
  name: 'wps_ppt_create_kpi_cards',
  description: ` Create KPI cards on a slide.

Each KPI card contains:
- title: metric name (such as "Sales" or "Growth rate")
- value: metric value (such as "RM1.28M" or "+15.3%")
- trend: trend (up/down/flat), optional
- color: card colour (hexadecimal), optional

Use for:
- "Create a set of KPI cards"
- "Show the sales metrics on slide 2"
- "Add a performance board"`,
  category: ToolCategory.PRESENTATION,
  inputSchema: {
    type: 'object',
    properties: {
      slideIndex: {
        type: 'number',
        description: 'Slide number (starting from 1)',
      },
      data: {
        type: 'array',
        description: 'KPI data array. Each item has title (metric name), value (metric value), trend (up/down/flat, optional) and color (optional)',
        items: {
          type: 'object',
          properties: {
            title: { type: 'string', description: 'Metric name' },
            value: { type: 'string', description: 'Metric value' },
            trend: { type: 'string', description: 'Trend', enum: ['up', 'down', 'flat'] },
            color: { type: 'string', description: 'Card colour (hexadecimal)' },
          },
          required: ['title', 'value'],
        },
      },
    },
    required: ['slideIndex', 'data'],
  },
};

export const createKpiCardsHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { slideIndex, data } = args as {
    slideIndex: number;
    data: Array<{
      title: string;
      value: string;
      trend?: string;
      color?: string;
    }>;
  };

  try {
    const response = await wpsClient.executeMethod<{
      success: boolean;
      message: string;
      cardCount: number;
    }>(
      'createKpiCards',
      { slideIndex, data },
      WpsAppType.PRESENTATION
    );

    if (response.success && response.data) {
      let output = `KPI cards created!\nSlide: ${slideIndex}\nCards: ${response.data.cardCount}\n\nMetrics:\n`;
      data.forEach((item) => {
        const trendIcon = item.trend === 'up' ? '↑' : item.trend === 'down' ? '↓' : '→';
        output += `- ${item.title}: ${item.value} ${item.trend ? trendIcon : ''}\n`;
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
        content: [{ type: 'text', text: ` Failed to create KPI cards: ${response.error}` }],
        error: response.error,
      };
    }
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Error creating KPI cards: ${errMsg}` }],
      error: errMsg,
    };
  }
};

/**
 * create a styled table
 * Insert a pre-styled table
 */
export const createStyledTableDefinition: ToolDefinition = {
  name: 'wps_ppt_create_styled_table',
  description: ` Create a pre-styled table on a slide.

Table data is a two-dimensional array with headers in the first row.
Example: [["Name","Score"],["Ali","95"],["Siti","88"]]

Supported styles:
- blue: blue theme (default)
- green: green theme
- orange: orange theme
- gray: grey theme
- dark: dark theme
- striped: striped rows

Use for:
- "Create a data table with a blue theme"
- "Insert a styled table"
- "Add a score table to slide 3"`,
  category: ToolCategory.PRESENTATION,
  inputSchema: {
    type: 'object',
    properties: {
      slideIndex: {
        type: 'number',
        description: 'Slide number (starting from 1)',
      },
      data: {
        type: 'array',
        description: 'Table data as a two-dimensional array, headers in the first row',
        items: {
          type: 'array',
          items: { type: 'string' },
        },
      },
      style: {
        type: 'string',
        description: 'Table style, default blue',
      },
    },
    required: ['slideIndex', 'data'],
  },
};

export const createStyledTableHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { slideIndex, data, style } = args as {
    slideIndex: number;
    data: string[][];
    style?: string;
  };

  try {
    const response = await wpsClient.executeMethod<{
      success: boolean;
      message: string;
      rows: number;
      cols: number;
    }>(
      'createStyledTable',
      { slideIndex, data, style: style || 'blue' },
      WpsAppType.PRESENTATION
    );

    if (response.success && response.data) {
      const styleNames: Record<string, string> = {
        blue: 'blue theme',
        green: 'green theme',
        orange: 'orange theme',
        gray: 'grey theme',
        dark: 'dark theme',
        striped: 'striped',
      };

      return {
        id: uuidv4(),
        success: true,
        content: [
          {
            type: 'text',
            text: ` Styled table created!\nSlide: ${slideIndex}\nSize: ${response.data.rows} rows × ${response.data.cols} columns\nStyle: ${styleNames[style || 'blue'] || style}`,
          },
        ],
      };
    } else {
      return {
        id: uuidv4(),
        success: false,
        content: [{ type: 'text', text: ` Failed to create the styled table: ${response.error}` }],
        error: response.error,
      };
    }
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Error creating the styled table: ${errMsg}` }],
      error: errMsg,
    };
  }
};

/**
 * add a title decoration
 * Add a decorative element to a slide title (underline, colour block, icon and more)
 */
export const addTitleDecorationDefinition: ToolDefinition = {
  name: 'wps_ppt_add_title_decoration',
  description: ` Add a decorative element to a slide title.

Supported decorations:
- underline: line under the title
- block: colour block behind the title
- sidebar: vertical bar at the side
- bracket: brackets around the title
- gradient_bar: gradient bar

Use for:
- "Add a decorative line to the title"
- "Make the title look better"
- "Add a decorative side bar"`,
  category: ToolCategory.PRESENTATION,
  inputSchema: {
    type: 'object',
    properties: {
      slideIndex: {
        type: 'number',
        description: 'Slide number (starting from 1)',
      },
      style: {
        type: 'string',
        description: 'Decoration style, default underline',
      },
    },
    required: ['slideIndex'],
  },
};

export const addTitleDecorationHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { slideIndex, style } = args as {
    slideIndex: number;
    style?: string;
  };

  try {
    const response = await wpsClient.executeMethod<{
      success: boolean;
      message: string;
    }>(
      'addTitleDecoration',
      { slideIndex, style: style || 'underline' },
      WpsAppType.PRESENTATION
    );

    if (response.success) {
      const styleNames: Record<string, string> = {
        underline: 'underline',
        block: 'colour block behind the title',
        sidebar: 'vertical bar at the side',
        bracket: 'brackets around the title',
        gradient_bar: 'gradient bar',
      };

      return {
        id: uuidv4(),
        success: true,
        content: [
          {
            type: 'text',
            text: ` Title decoration added!\nSlide: ${slideIndex}\nDecoration: ${styleNames[style || 'underline'] || style}`,
          },
        ],
      };
    } else {
      return {
        id: uuidv4(),
        success: false,
        content: [{ type: 'text', text: ` Failed to add the title decoration: ${response.error}` }],
        error: response.error,
      };
    }
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Error adding the title decoration: ${errMsg}` }],
      error: errMsg,
    };
  }
};

/**
 * Add a page indicator
 * Add a page number or progress indicator to slides
 */
export const addPageIndicatorDefinition: ToolDefinition = {
  name: 'wps_ppt_add_page_indicator',
  description: ` Add a page indicator to the presentation.

Supported positions:
- bottom-right: bottom right (default)
- bottom-center: bottom centre
- bottom-left: bottom left

Use for:
- "Add page numbers to the PPT"
- "Add a page indicator at the bottom right"
- "Add a page progress indicator"`,
  category: ToolCategory.PRESENTATION,
  inputSchema: {
    type: 'object',
    properties: {
      position: {
        type: 'string',
        description: 'Page number position',
        enum: ['bottom-right', 'bottom-center', 'bottom-left'],
      },
    },
    required: [],
  },
};

export const addPageIndicatorHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { position } = args as {
    position?: string;
  };

  try {
    const response = await wpsClient.executeMethod<{
      success: boolean;
      message: string;
      slideCount: number;
    }>(
      'addPageIndicator',
      { position: position || 'bottom-right' },
      WpsAppType.PRESENTATION
    );

    if (response.success && response.data) {
      const posNames: Record<string, string> = {
        'bottom-right': 'bottom right',
        'bottom-center': 'bottom centre',
        'bottom-left': 'bottom left',
      };

      return {
        id: uuidv4(),
        success: true,
        content: [
          {
            type: 'text',
            text: ` Page indicator added!\nPosition: ${posNames[position || 'bottom-right'] || position}\nSlides: ${response.data.slideCount}`,
          },
        ],
      };
    } else {
      return {
        id: uuidv4(),
        success: false,
        content: [{ type: 'text', text: ` Failed to add the page indicator: ${response.error}` }],
        error: response.error,
      };
    }
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Error adding the page indicator: ${errMsg}` }],
      error: errMsg,
    };
  }
};

/**
 * Set a gradient background
 * Set a gradient background on a slide
 */
export const setBackgroundGradientDefinition: ToolDefinition = {
  name: 'wps_ppt_set_background_gradient',
  description: ` Set a gradient background on a slide.

Gradient object (gradient) properties:
- type: gradient type (linear/radial), default linear
- angle: gradient angle (0-360 degrees), linear only, default 180
- colors: array of gradient colours (such as ["#1a1a2e", "#16213e", "#0f3460"])
- stops: array of colour stops (such as [0, 0.5, 1]), matching colors

Use for:
- "Set a blue gradient background"
- "Add a dark-to-light gradient to slide 2"
- "Set the PPT background to a gradient"`,
  category: ToolCategory.PRESENTATION,
  inputSchema: {
    type: 'object',
    properties: {
      slideIndex: {
        type: 'number',
        description: 'Slide number (starting from 1)',
      },
      gradient: {
        type: 'object',
        description: 'Gradient object with type (linear/radial), angle, colors (array of colours) and stops (array of stops)',
      },
    },
    required: ['slideIndex', 'gradient'],
  },
};

export const setBackgroundGradientHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { slideIndex, gradient } = args as {
    slideIndex: number;
    gradient: Record<string, unknown>;
  };

  try {
    const response = await wpsClient.executeMethod<{
      success: boolean;
      message: string;
    }>(
      'setBackgroundGradient',
      { slideIndex, gradient },
      WpsAppType.PRESENTATION
    );

    if (response.success) {
      const gradientType = gradient.type === 'radial' ? 'radial gradient' : 'linear gradient';
      const colors = Array.isArray(gradient.colors) ? (gradient.colors as string[]).join(' → ') : '';

      return {
        id: uuidv4(),
        success: true,
        content: [
          {
            type: 'text',
            text: ` Gradient background set!\nSlide: ${slideIndex}\nGradient type: ${gradientType}${gradient.angle ? `\nGradient angle: ${gradient.angle}°` : ''}${colors ? `\nColours: ${colors}` : ''}`,
          },
        ],
      };
    } else {
      return {
        id: uuidv4(),
        success: false,
        content: [{ type: 'text', text: ` Failed to set the gradient background: ${response.error}` }],
        error: response.error,
      };
    }
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Error setting the gradient background: ${errMsg}` }],
      error: errMsg,
    };
  }
};

/**
 * Export all advanced design Tools
 */
export const beautifyAdvancedTools: RegisteredTool[] = [
  { definition: applyColorSchemeDefinition, handler: applyColorSchemeHandler },
  { definition: autoBeautifySlideDefinition, handler: autoBeautifySlideHandler },
  { definition: beautifyAllSlidesDefinition, handler: beautifyAllSlidesHandler },
  { definition: createKpiCardsDefinition, handler: createKpiCardsHandler },
  { definition: createStyledTableDefinition, handler: createStyledTableHandler },
  { definition: addTitleDecorationDefinition, handler: addTitleDecorationHandler },
  { definition: addPageIndicatorDefinition, handler: addPageIndicatorHandler },
  { definition: setBackgroundGradientDefinition, handler: setBackgroundGradientHandler },
];

export default beautifyAdvancedTools;
