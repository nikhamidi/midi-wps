/**
 * Input: PPT chart and flowchart parameters
 * Output: chart and flowchart results
 * Pos: PPT chart and flowchart tools. If you change this file, update this header and the README in its folder.
 * PPT chart tools - charts, flowcharts, organisation charts and timelines
 * Inserts and styles charts in PPT, and creates flowcharts, organisation charts and timelines
 *
 * Contains:
 * - wps_ppt_insert_ppt_chart: Insert a chart
 * - wps_ppt_set_ppt_chart_data: Set the chart data
 * - wps_ppt_set_ppt_chart_style: Set the chart style
 * - wps_ppt_create_flow_chart: Create a flowchart
 * - wps_ppt_create_org_chart: Create an organisation chart
 * - wps_ppt_create_timeline: create a timeline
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

// ==================== 1. Insert a chart ====================

/**
 * Insert a chart
 * Insert a data chart on a slide
 */
export const insertPptChartDefinition: ToolDefinition = {
  name: 'wps_ppt_insert_ppt_chart',
  description: ` Insert a data chart on a slide.

Supported chart types:
- bar: column
- line: line
- pie: pie
- area: area
- scatter: scatter
- doughnut: donut
- radar: radar

Use for:
- "Insert a column chart on slide 2"
- "Add a pie chart of the sales data"
- "Insert a line chart to show the trend"`,
  category: ToolCategory.PRESENTATION,
  inputSchema: {
    type: 'object',
    properties: {
      slideIndex: {
        type: 'number',
        description: 'Slide number (starting from 1)',
      },
      chartType: {
        type: 'string',
        description: 'Chart type',
      },
      data: {
        type: 'object',
        description: 'Chart data with categories (array) and series (array, each with name and values)',
      },
      left: {
        type: 'number',
        description: 'Left offset of the chart (points), centred by default',
      },
      top: {
        type: 'number',
        description: 'Top offset of the chart (points), centred by default',
      },
    },
    required: ['slideIndex', 'chartType', 'data'],
  },
};

export const insertPptChartHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { slideIndex, chartType, data, left, top } = args as {
    slideIndex: number;
    chartType: string;
    data: Record<string, unknown>;
    left?: number;
    top?: number;
  };

  try {
    const response = await wpsClient.executeMethod<{
      success: boolean;
      message: string;
      chartIndex: number;
    }>(
      'insertPptChart',
      { slideIndex, chartType, data, left, top },
      WpsAppType.PRESENTATION
    );

    if (response.success && response.data) {
      const chartTypeName: Record<string, string> = {
        bar: 'column',
        line: 'line',
        pie: 'pie',
        area: 'area',
        scatter: 'scatter',
        doughnut: 'donut',
        radar: 'radar',
      };

      return {
        id: uuidv4(),
        success: true,
        content: [
          {
            type: 'text',
            text: ` Chart inserted!\nSlide: ${slideIndex}\nType: ${chartTypeName[chartType] || chartType}\nChart index: ${response.data.chartIndex}`,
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

// ==================== 2. Set the chart data ====================

/**
 * Set the chart data
 * Update the data of an existing chart
 */
export const setPptChartDataDefinition: ToolDefinition = {
  name: 'wps_ppt_set_ppt_chart_data',
  description: ` Update the data of an existing chart on a slide.

Use for:
- "Update the chart data on slide 2"
- "Change the chart data"
- "Replace the values in the chart"`,
  category: ToolCategory.PRESENTATION,
  inputSchema: {
    type: 'object',
    properties: {
      slideIndex: {
        type: 'number',
        description: 'Slide number (starting from 1)',
      },
      chartIndex: {
        type: 'number',
        description: 'Chart index (starting from 1)',
      },
      data: {
        type: 'object',
        description: 'New chart data with categories (array) and series (array)',
      },
    },
    required: ['slideIndex', 'chartIndex', 'data'],
  },
};

export const setPptChartDataHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { slideIndex, chartIndex, data } = args as {
    slideIndex: number;
    chartIndex: number;
    data: Record<string, unknown>;
  };

  try {
    const response = await wpsClient.executeMethod<{
      success: boolean;
      message: string;
    }>(
      'setPptChartData',
      { slideIndex, chartIndex, data },
      WpsAppType.PRESENTATION
    );

    if (response.success) {
      return {
        id: uuidv4(),
        success: true,
        content: [
          {
            type: 'text',
            text: ` Chart data updated!\nSlide: ${slideIndex}\nChart: ${chartIndex}`,
          },
        ],
      };
    } else {
      return {
        id: uuidv4(),
        success: false,
        content: [{ type: 'text', text: ` Failed to update the chart data: ${response.error}` }],
        error: response.error,
      };
    }
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Error updating the chart data: ${errMsg}` }],
      error: errMsg,
    };
  }
};

// ==================== 3. Set the chart style ====================

/**
 * Set the chart style
 * Change the colours, fonts, legend and other styles of a chart
 */
export const setPptChartStyleDefinition: ToolDefinition = {
  name: 'wps_ppt_set_ppt_chart_style',
  description: ` Set the style of a chart on a slide.

Style properties (passed in the style object):
- colorScheme: Colour scheme name
- showLegend: Whether to show the legend
- legendPosition: legend position (top/bottom/left/right)
- showDataLabels: Whether to show data labels
- fontSize: font size
- title: chart title

Use for:
- "Change the chart to blue tones"
- "Show the data labels on the chart"
- "Move the legend to the bottom"`,
  category: ToolCategory.PRESENTATION,
  inputSchema: {
    type: 'object',
    properties: {
      slideIndex: {
        type: 'number',
        description: 'Slide number (starting from 1)',
      },
      chartIndex: {
        type: 'number',
        description: 'Chart index (starting from 1)',
      },
      style: {
        type: 'object',
        description: 'Chart style object',
      },
    },
    required: ['slideIndex', 'chartIndex', 'style'],
  },
};

export const setPptChartStyleHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { slideIndex, chartIndex, style } = args as {
    slideIndex: number;
    chartIndex: number;
    style: Record<string, unknown>;
  };

  try {
    const response = await wpsClient.executeMethod<{
      success: boolean;
      message: string;
    }>(
      'setPptChartStyle',
      { slideIndex, chartIndex, style },
      WpsAppType.PRESENTATION
    );

    if (response.success) {
      const styleItems = Object.keys(style).join(', ');
      return {
        id: uuidv4(),
        success: true,
        content: [
          {
            type: 'text',
            text: ` Chart style set!\nSlide: ${slideIndex}\nChart: ${chartIndex}\nUpdated properties: ${styleItems}`,
          },
        ],
      };
    } else {
      return {
        id: uuidv4(),
        success: false,
        content: [{ type: 'text', text: ` Failed to set the chart style: ${response.error}` }],
        error: response.error,
      };
    }
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Error setting the chart style: ${errMsg}` }],
      error: errMsg,
    };
  }
};

// ==================== 4. Create a flowchart ====================

/**
 * Create a flowchart
 * Create a flowchart on a slide, with nodes and connectors laid out automatically
 */
export const createFlowChartDefinition: ToolDefinition = {
  name: 'wps_ppt_create_flow_chart',
  description: ` Create a flowchart on a slide.

nodes array, each node contains:
- id: node identifier
- text: text shown in the node
- type: node type (process/decision/start/end)

connections array, each connection contains:
- from: source node id
- to: target node id
- label: connector label (optional)

Use for:
- "Create an approval flowchart"
- "Draw a workflow chart"
- "Make a decision flowchart"`,
  category: ToolCategory.PRESENTATION,
  inputSchema: {
    type: 'object',
    properties: {
      slideIndex: {
        type: 'number',
        description: 'Slide number (starting from 1)',
      },
      nodes: {
        type: 'array',
        description: 'Array of flowchart nodes',
        items: {
          type: 'object',
          properties: {
            id: { type: 'string', description: 'Unique node identifier' },
            text: { type: 'string', description: 'text shown in the node' },
            type: { type: 'string', description: 'Node type: process/decision/start/end' },
          },
          required: ['id', 'text'],
        },
      },
      connections: {
        type: 'array',
        description: 'Array of connections between nodes (optional)',
        items: {
          type: 'object',
          properties: {
            from: { type: 'string', description: 'source node id' },
            to: { type: 'string', description: 'target node id' },
            label: { type: 'string', description: 'Connector label' },
          },
          required: ['from', 'to'],
        },
      },
    },
    required: ['slideIndex', 'nodes'],
  },
};

export const createFlowChartHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { slideIndex, nodes, connections } = args as {
    slideIndex: number;
    nodes: Array<Record<string, unknown>>;
    connections?: Array<Record<string, unknown>>;
  };

  try {
    const response = await wpsClient.executeMethod<{
      success: boolean;
      message: string;
      nodeCount: number;
      connectionCount: number;
    }>(
      'createFlowChart',
      { slideIndex, nodes, connections: connections || [] },
      WpsAppType.PRESENTATION
    );

    if (response.success && response.data) {
      return {
        id: uuidv4(),
        success: true,
        content: [
          {
            type: 'text',
            text: ` Flowchart created!\nSlide: ${slideIndex}\nNodes: ${response.data.nodeCount}\nConnectors: ${response.data.connectionCount}`,
          },
        ],
      };
    } else {
      return {
        id: uuidv4(),
        success: false,
        content: [{ type: 'text', text: ` Failed to create the flowchart: ${response.error}` }],
        error: response.error,
      };
    }
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Error creating the flowchart: ${errMsg}` }],
      error: errMsg,
    };
  }
};

// ==================== 5. Create an organisation chart ====================

/**
 * Create an organisation chart
 * Create an organisation chart from hierarchical data
 */
export const createOrgChartDefinition: ToolDefinition = {
  name: 'wps_ppt_create_org_chart',
  description: ` Create an organisation chart on a slide.

data object format (tree):
- name: node name (such as a person or position)
- title: node subtitle (such as a department or role)
- children: array of child nodes (recursive)

Use for:
- "Create a company organisation chart"
- "Draw a department hierarchy"
- "Generate a team structure chart"`,
  category: ToolCategory.PRESENTATION,
  inputSchema: {
    type: 'object',
    properties: {
      slideIndex: {
        type: 'number',
        description: 'Slide number (starting from 1)',
      },
      data: {
        type: 'object',
        description: 'Organisation data (tree) with name, title and children fields',
      },
    },
    required: ['slideIndex', 'data'],
  },
};

export const createOrgChartHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { slideIndex, data } = args as {
    slideIndex: number;
    data: Record<string, unknown>;
  };

  try {
    const response = await wpsClient.executeMethod<{
      success: boolean;
      message: string;
      nodeCount: number;
      levelCount: number;
    }>(
      'createOrgChart',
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
            text: ` Organisation chart created!\nSlide: ${slideIndex}\nNodes: ${response.data.nodeCount}\nLevels: ${response.data.levelCount}`,
          },
        ],
      };
    } else {
      return {
        id: uuidv4(),
        success: false,
        content: [{ type: 'text', text: ` Failed to create the organisation chart: ${response.error}` }],
        error: response.error,
      };
    }
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Error creating the organisation chart: ${errMsg}` }],
      error: errMsg,
    };
  }
};

// ==================== 6. create a timeline ====================

/**
 * create a timeline
 * Create a timeline on a slide from event data
 */
export const createTimelineDefinition: ToolDefinition = {
  name: 'wps_ppt_create_timeline',
  description: ` Create a timeline on a slide.

events array, each event contains:
- date: date or time label
- title: event title
- description: event description (optional)

Use for:
- "Create a project milestone timeline"
- "Draw a company history timeline"
- "Make a timeline of historical events"`,
  category: ToolCategory.PRESENTATION,
  inputSchema: {
    type: 'object',
    properties: {
      slideIndex: {
        type: 'number',
        description: 'Slide number (starting from 1)',
      },
      events: {
        type: 'array',
        description: 'Array of timeline events',
        items: {
          type: 'object',
          properties: {
            date: { type: 'string', description: 'date or time label' },
            title: { type: 'string', description: 'event title' },
            description: { type: 'string', description: 'Event description' },
          },
          required: ['date', 'title'],
        },
      },
    },
    required: ['slideIndex', 'events'],
  },
};

export const createTimelineHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { slideIndex, events } = args as {
    slideIndex: number;
    events: Array<Record<string, unknown>>;
  };

  try {
    const response = await wpsClient.executeMethod<{
      success: boolean;
      message: string;
      eventCount: number;
    }>(
      'createTimeline',
      { slideIndex, events },
      WpsAppType.PRESENTATION
    );

    if (response.success && response.data) {
      return {
        id: uuidv4(),
        success: true,
        content: [
          {
            type: 'text',
            text: ` Timeline created!\nSlide: ${slideIndex}\nEvents: ${response.data.eventCount}`,
          },
        ],
      };
    } else {
      return {
        id: uuidv4(),
        success: false,
        content: [{ type: 'text', text: ` Failed to create the timeline: ${response.error}` }],
        error: response.error,
      };
    }
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Error creating the timeline: ${errMsg}` }],
      error: errMsg,
    };
  }
};

/**
 * Export all chart and flowchart Tools
 */
export const chartFlowTools: RegisteredTool[] = [
  { definition: insertPptChartDefinition, handler: insertPptChartHandler },
  { definition: setPptChartDataDefinition, handler: setPptChartDataHandler },
  { definition: setPptChartStyleDefinition, handler: setPptChartStyleHandler },
  { definition: createFlowChartDefinition, handler: createFlowChartHandler },
  { definition: createOrgChartDefinition, handler: createOrgChartHandler },
  { definition: createTimelineDefinition, handler: createTimelineHandler },
];

export default chartFlowTools;
