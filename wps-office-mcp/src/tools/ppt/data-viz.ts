/**
 * Input: PPT data visualisation and layout parameters
 * Output: data visualisation and layout results
 * Pos: PPT data visualisation tools. If you change this file, update this header and the README in its folder.
 * PPT data visualisation tools - progress bars, gauges, mini charts, donut charts and layout
 *
 * Contains:
 * - wps_ppt_create_progress_bar: Create a progress bar
 * - wps_ppt_create_gauge: Create a gauge
 * - wps_ppt_create_mini_charts: create mini charts
 * - wps_ppt_create_donut_chart: create a donut chart
 * - wps_ppt_auto_layout: automatic layout
 * - wps_ppt_smart_distribute: distribute evenly
 * - wps_ppt_create_grid: Create a grid layout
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

// ==================== Data visualisation ====================

/**
 * Create a progress bar
 * Create a progress bar on a slide
 */
export const createProgressBarDefinition: ToolDefinition = {
  name: 'wps_ppt_create_progress_bar',
  description: ` Create a progress bar on a slide.

Takes a progress value and label text, and draws a progress bar.

Use for:
- "Add an 80% progress bar"
- "Create a progress bar for project completion"
- "Make a progress bar to show a KPI"`,
  category: ToolCategory.PRESENTATION,
  inputSchema: {
    type: 'object',
    properties: {
      slideIndex: {
        type: 'number',
        description: 'Slide number (starting from 1)',
      },
      value: {
        type: 'number',
        description: 'Progress value (0-100)',
      },
      label: {
        type: 'string',
        description: 'Optional label text, such as "Project progress" or "Completion rate""',
      },
    },
    required: ['slideIndex', 'value'],
  },
};

export const createProgressBarHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { slideIndex, value, label } = args as {
    slideIndex: number;
    value: number;
    label?: string;
  };

  try {
    const response = await wpsClient.executeMethod<{
      success: boolean;
      message: string;
      shapeId?: number;
    }>(
      'createProgressBar',
      { slideIndex, value, label: label || '' },
      WpsAppType.PRESENTATION
    );

    if (response.success && response.data) {
      return {
        id: uuidv4(),
        success: true,
        content: [
          {
            type: 'text',
            text: ` Progress bar created!\nSlide: ${slideIndex}\nProgress: ${value}%${label ? `\nLabel: ${label}` : ''}`,
          },
        ],
      };
    } else {
      return {
        id: uuidv4(),
        success: false,
        content: [{ type: 'text', text: ` Failed to create the progress bar: ${response.error}` }],
        error: response.error,
      };
    }
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Error creating the progress bar: ${errMsg}` }],
      error: errMsg,
    };
  }
};

/**
 * Create a gauge
 * Create a gauge chart on a slide
 */
export const createGaugeDefinition: ToolDefinition = {
  name: 'wps_ppt_create_gauge',
  description: ` Create a gauge chart on a slide.

Shows a number such as a KPI or completion rate.

Use for:
- "Create a gauge to show the score"
- "Add a speedometer-style chart"
- "Make a KPI gauge"`,
  category: ToolCategory.PRESENTATION,
  inputSchema: {
    type: 'object',
    properties: {
      slideIndex: {
        type: 'number',
        description: 'Slide number (starting from 1)',
      },
      value: {
        type: 'number',
        description: 'Current value',
      },
      max: {
        type: 'number',
        description: 'Maximum value, default 100',
      },
    },
    required: ['slideIndex', 'value'],
  },
};

export const createGaugeHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { slideIndex, value, max } = args as {
    slideIndex: number;
    value: number;
    max?: number;
  };

  const maxValue = max || 100;

  try {
    const response = await wpsClient.executeMethod<{
      success: boolean;
      message: string;
      shapeId?: number;
    }>(
      'createGauge',
      { slideIndex, value, max: maxValue },
      WpsAppType.PRESENTATION
    );

    if (response.success && response.data) {
      return {
        id: uuidv4(),
        success: true,
        content: [
          {
            type: 'text',
            text: ` Gauge created!\nSlide: ${slideIndex}\nCurrent value: ${value}\nMaximum: ${maxValue}\nPercentage: ${Math.round((value / maxValue) * 100)}%`,
          },
        ],
      };
    } else {
      return {
        id: uuidv4(),
        success: false,
        content: [{ type: 'text', text: ` Failed to create the gauge: ${response.error}` }],
        error: response.error,
      };
    }
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Error creating the gauge: ${errMsg}` }],
      error: errMsg,
    };
  }
};

/**
 * create mini charts
 * Create mini charts on a slide (sparkline style)
 */
export const createMiniChartsDefinition: ToolDefinition = {
  name: 'wps_ppt_create_mini_charts',
  description: ` Create mini charts on a slide.

Draws compact sparkline charts from a data array.

Use for:
- "Create a set of mini trend charts"
- "Add a sparkline chart"
- "Show the data trend with small charts"`,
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
        description: 'Data array, such as [{label:"Q1",values:[10,20,30]},{label:"Q2",values:[15,25,35]}]',
        items: { type: 'object' },
      },
    },
    required: ['slideIndex', 'data'],
  },
};

export const createMiniChartsHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { slideIndex, data } = args as {
    slideIndex: number;
    data: Array<Record<string, unknown>>;
  };

  try {
    const response = await wpsClient.executeMethod<{
      success: boolean;
      message: string;
      chartCount: number;
    }>(
      'createMiniCharts',
      { slideIndex, data },
      WpsAppType.PRESENTATION
    );

    if (response.success && response.data) {
      return {
        id: uuidv4(),
        success: true,
        content: [
          {
            type: 'text',
            text: ` Mini charts created!\nSlide: ${slideIndex}\nCharts: ${response.data.chartCount}\nData groups: ${data.length}`,
          },
        ],
      };
    } else {
      return {
        id: uuidv4(),
        success: false,
        content: [{ type: 'text', text: ` Failed to create the mini charts: ${response.error}` }],
        error: response.error,
      };
    }
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Error creating the mini charts: ${errMsg}` }],
      error: errMsg,
    };
  }
};

/**
 * create a donut chart
 * Create a donut chart on a slide
 */
export const createDonutChartDefinition: ToolDefinition = {
  name: 'wps_ppt_create_donut_chart',
  description: ` Create a donut chart on a slide.

Shows shares, distribution and similar data.

Use for:
- "Create a donut chart of market share"
- "Make a donut chart"
- "Show the share of each department in a donut chart"`,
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
        description: 'Data array, such as [{label:"Product A",value:40},{label:"Product B",value:30},{label:"Other",value:30}]',
        items: { type: 'object' },
      },
    },
    required: ['slideIndex', 'data'],
  },
};

export const createDonutChartHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { slideIndex, data } = args as {
    slideIndex: number;
    data: Array<Record<string, unknown>>;
  };

  try {
    const response = await wpsClient.executeMethod<{
      success: boolean;
      message: string;
      shapeId?: number;
    }>(
      'createDonutChart',
      { slideIndex, data },
      WpsAppType.PRESENTATION
    );

    if (response.success && response.data) {
      return {
        id: uuidv4(),
        success: true,
        content: [
          {
            type: 'text',
            text: ` Donut chart created!\nSlide: ${slideIndex}\nItems: ${data.length}`,
          },
        ],
      };
    } else {
      return {
        id: uuidv4(),
        success: false,
        content: [{ type: 'text', text: ` Failed to create the donut chart: ${response.error}` }],
        error: response.error,
      };
    }
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Error creating the donut chart: ${errMsg}` }],
      error: errMsg,
    };
  }
};

// ==================== Layout ====================

/**
 * automatic layout
 * Adjust the layout of all elements on a slide
 */
export const autoLayoutDefinition: ToolDefinition = {
  name: 'wps_ppt_auto_layout',
  description: ` Automatically arrange all elements on a slide.

Analyses the position and size of elements and improves the layout.

Use for:
- "Arrange this slide automatically"
- "Tidy up the layout"
- "Align the elements automatically"`,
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

export const autoLayoutHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { slideIndex } = args as {
    slideIndex: number;
  };

  try {
    const response = await wpsClient.executeMethod<{
      success: boolean;
      message: string;
      adjustedCount?: number;
    }>(
      'autoLayout',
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
            text: ` Automatic layout done!\nSlide: ${slideIndex}${response.data?.adjustedCount ? `\nElements adjusted: ${response.data.adjustedCount}` : ''}`,
          },
        ],
      };
    } else {
      return {
        id: uuidv4(),
        success: false,
        content: [{ type: 'text', text: ` Automatic layout failed: ${response.error}` }],
        error: response.error,
      };
    }
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Automatic layout error: ${errMsg}` }],
      error: errMsg,
    };
  }
};

/**
 * distribute evenly
 * Distribute the given shapes evenly
 */
export const smartDistributeDefinition: ToolDefinition = {
  name: 'wps_ppt_smart_distribute',
  description: ` Distribute the given shapes evenly.

Calculates the spacing so the shapes are evenly spread.

Use for:
- "Space these shapes evenly"
- "Distribute the selected objects evenly"
- "Arrange these elements"`,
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
        description: 'Array of shape indexes to distribute, such as [1,2,3,4]',
        items: { type: 'number' },
      },
    },
    required: ['slideIndex', 'shapeIndices'],
  },
};

export const smartDistributeHandler: ToolHandler = async (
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
    }>(
      'smartDistribute',
      { slideIndex, shapeIndices },
      WpsAppType.PRESENTATION
    );

    if (response.success) {
      return {
        id: uuidv4(),
        success: true,
        content: [
          {
            type: 'text',
            text: ` Shapes distributed!\nSlide: ${slideIndex}\nShapes: ${shapeIndices.length} (indexes: ${shapeIndices.join(', ')})`,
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

/**
 * Create a grid layout
 * Create a grid layout on a slide
 */
export const createGridDefinition: ToolDefinition = {
  name: 'wps_ppt_create_grid',
  description: ` Create a grid layout on a slide.

Creates evenly spaced grid areas from a number of rows and columns.

Use for:
- "Create a 2x3 grid layout"
- "Make a 3x3 grid"
- "Set up a 4-column grid"`,
  category: ToolCategory.PRESENTATION,
  inputSchema: {
    type: 'object',
    properties: {
      slideIndex: {
        type: 'number',
        description: 'Slide number (starting from 1)',
      },
      rows: {
        type: 'number',
        description: 'Rows',
      },
      cols: {
        type: 'number',
        description: 'Columns',
      },
    },
    required: ['slideIndex', 'rows', 'cols'],
  },
};

export const createGridHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { slideIndex, rows, cols } = args as {
    slideIndex: number;
    rows: number;
    cols: number;
  };

  try {
    const response = await wpsClient.executeMethod<{
      success: boolean;
      message: string;
      cellCount?: number;
    }>(
      'createGrid',
      { slideIndex, rows, cols },
      WpsAppType.PRESENTATION
    );

    if (response.success) {
      return {
        id: uuidv4(),
        success: true,
        content: [
          {
            type: 'text',
            text: ` Grid layout created!\nSlide: ${slideIndex}\nLayout: ${rows} rows x ${cols} columns\nCells: ${rows * cols}`,
          },
        ],
      };
    } else {
      return {
        id: uuidv4(),
        success: false,
        content: [{ type: 'text', text: ` Failed to create the grid layout: ${response.error}` }],
        error: response.error,
      };
    }
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Error creating the grid layout: ${errMsg}` }],
      error: errMsg,
    };
  }
};

/**
 * Export all data visualisation and layout Tools
 */
export const dataVizTools: RegisteredTool[] = [
  // Data visualisation
  { definition: createProgressBarDefinition, handler: createProgressBarHandler },
  { definition: createGaugeDefinition, handler: createGaugeHandler },
  { definition: createMiniChartsDefinition, handler: createMiniChartsHandler },
  { definition: createDonutChartDefinition, handler: createDonutChartHandler },
  // Layout
  { definition: autoLayoutDefinition, handler: autoLayoutHandler },
  { definition: smartDistributeDefinition, handler: smartDistributeHandler },
  { definition: createGridDefinition, handler: createGridHandler },
];

export default dataVizTools;
