/**
 * Input: chart tool parameters
 * Output: chart create, update and export results
 * Pos: Excel chart tools. If you change this file, update this header and the README in its folder.
 * Excel chart tools - data visualisation
 * Creates charts, updates their properties and exports charts and ranges as images
 *
 * Contains:
 * - wps_excel_create_chart: create a chart (column, line, pie, scatter and more)
 * - wps_excel_update_chart: update chart properties (title, colours, legend and more)
 * - wps_excel_export_chart_as_image: export a worksheet chart as an image (native Chart.Export API)
 * - wps_excel_export_range_as_image: export a range as an image (Range.CopyPicture + temporary ChartObject)
 *
 * @date 2026-01-24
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
 * Supported chart types
 * WPS Excel main chart types
 */
export enum ChartType {
  /** Clustered column - most common, compares values */
  COLUMN_CLUSTERED = 'column_clustered',
  /** Stacked column - parts of a whole */
  COLUMN_STACKED = 'column_stacked',
  /** Clustered bar - horizontal columns */
  BAR_CLUSTERED = 'bar_clustered',
  /** Line - trends */
  LINE = 'line',
  /** Line with data markers */
  LINE_MARKERS = 'line_markers',
  /** Pie - shares */
  PIE = 'pie',
  /** Donut - hollow pie */
  DOUGHNUT = 'doughnut',
  /** Scatter - correlation */
  SCATTER = 'scatter',
  /** Area - size of change */
  AREA = 'area',
  /** Radar - comparison across dimensions */
  RADAR = 'radar',
}

/**
 * Chart type to WPS constant
 * WPS SDK uses the Excel XlChartType constants
 */
const CHART_TYPE_MAP: Record<ChartType, number> = {
  [ChartType.COLUMN_CLUSTERED]: 51,    // xlColumnClustered
  [ChartType.COLUMN_STACKED]: 52,      // xlColumnStacked
  [ChartType.BAR_CLUSTERED]: 57,       // xlBarClustered
  [ChartType.LINE]: 4,                  // xlLine
  [ChartType.LINE_MARKERS]: 65,        // xlLineMarkers
  [ChartType.PIE]: 5,                   // xlPie
  [ChartType.DOUGHNUT]: -4120,         // xlDoughnut
  [ChartType.SCATTER]: -4169,          // xlXYScatter
  [ChartType.AREA]: 1,                  // xlArea
  [ChartType.RADAR]: -4151,            // xlRadar
};

/**
 * Create chart tool
 * Creates charts of various types from a data range
 */
export const createChartDefinition: ToolDefinition = {
  name: 'wps_excel_create_chart',
  description: ` Create a chart in Excel. Supports column, line, pie, scatter and other types.

Use for:
- "Make a column chart from A1:B10" -> creates column_clustered
- "Turn this data into a line chart to see the trend" -> creates line
- "Show the share of each department" -> creates a pie chart
- "Analyse the correlation between two variables" -> creates a scatter chart

Supported chart types:
- column_clustered: clustered column (default, most common)
- column_stacked: stacked column
- bar_clustered: clustered bar
- line: line
- line_markers: line with markers
- pie: pie
- doughnut: donut
- scatter: scatter
- area: area
- radar: radar `,
  category: ToolCategory.SPREADSHEET,
  inputSchema: {
    type: 'object',
    properties: {
      data_range: {
        type: 'string',
        description: 'Data range, such as A1:C10, the source of the chart data',
      },
      chart_type: {
        type: 'string',
        description: 'Chart type, default column_clustered (clustered column)',
        enum: Object.values(ChartType),
      },
      title: {
        type: 'string',
        description: 'Chart title, such as "Sales trend"',
      },
      position: {
        type: 'object',
        description: 'Chart position. Defaults to the right of the data',
        properties: {
          left: {
            type: 'number',
            description: 'Left offset (pixels)',
          },
          top: {
            type: 'number',
            description: 'Top offset (pixels)',
          },
          width: {
            type: 'number',
            description: 'Chart width (pixels), default 480',
          },
          height: {
            type: 'number',
            description: 'Chart height (pixels), default 300',
          },
        },
      },
      sheet: {
        type: 'string',
        description: 'Worksheet name. Defaults to the active worksheet',
      },
      has_header: {
        type: 'boolean',
        description: 'Whether the first row is a header, default true',
      },
      show_legend: {
        type: 'boolean',
        description: 'Whether to show the legend, default true',
      },
      show_data_labels: {
        type: 'boolean',
        description: 'Whether to show data labels, default false',
      },
    },
    required: ['data_range'],
  },
};

export const createChartHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const {
    data_range,
    chart_type = ChartType.COLUMN_CLUSTERED,
    title,
    position,
    sheet,
    has_header = true,
    show_legend = true,
    show_data_labels = false,
  } = args as {
    data_range: string;
    chart_type?: ChartType;
    title?: string;
    position?: {
      left?: number;
      top?: number;
      width?: number;
      height?: number;
    };
    sheet?: string;
    has_header?: boolean;
    show_legend?: boolean;
    show_data_labels?: boolean;
  };

  // Validate the data range
  if (!data_range || !/^[A-Z]+[0-9]+(:[A-Z]+[0-9]+)?$/i.test(data_range)) {
    return {
      id: uuidv4(),
      success: false,
      content: [
        {
          type: 'text',
          text: ` Invalid data range, it should look like A1:C10. Received: ${data_range}`,
        },
      ],
      error: 'Invalid data range',
    };
  }

  // Validate the chart type
  const validChartTypes = Object.values(ChartType);
  if (!validChartTypes.includes(chart_type as ChartType)) {
    return {
      id: uuidv4(),
      success: false,
      content: [
        {
          type: 'text',
          text: ` Unsupported chart type: ${chart_type}\nSupported types: ${validChartTypes.join(', ')}`,
        },
      ],
      error: 'Invalid chart type',
    };
  }

  try {
    // Get the WPS chart type constant
    const wpsChartType = CHART_TYPE_MAP[chart_type as ChartType];

    const response = await wpsClient.executeMethod<{
      chartName: string;
      chartIndex: number;
      dataRange: string;
      chartType: string;
      position: { left: number; top: number; width: number; height: number };
    }>(
      'createChart',
      {
        dataRange: data_range,
        chartType: wpsChartType,
        chartTypeName: chart_type,
        title: title || '',
        position: {
          left: position?.left,
          top: position?.top,
          width: position?.width || 480,
          height: position?.height || 300,
        },
        sheet,
        hasHeader: has_header,
        showLegend: show_legend,
        showDataLabels: show_data_labels,
      },
      WpsAppType.SPREADSHEET
    );

    if (!response.success || !response.data) {
      return {
        id: uuidv4(),
        success: false,
        content: [
          { type: 'text', text: ` Failed to create the chart: ${response.error || 'unknown error'}` },
        ],
        error: response.error,
      };
    }

    const result = response.data;
    const pos = result.position || { left: 0, top: 0, width: 400, height: 300 };

    return {
      id: uuidv4(),
      success: true,
      content: [
        {
          type: 'text',
          text: ` Chart created!
Chart name: ${result.chartName || 'Chart'}
Chart index: ${result.chartIndex || 1}
Data range: ${result.dataRange || data_range}
Chart type: ${chart_type}
Position: left ${pos.left}px, top ${pos.top}px
Size: ${pos.width}x${pos.height}px

Tip: use wps_excel_update_chart to change the title, colours and other properties `,
        },
      ],
    };
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Error creating the chart: ${errMsg}` }],
      error: errMsg,
    };
  }
};

/**
 * Update chart tool
 * Can change the title, colours, legend, data labels and more
 */
export const updateChartDefinition: ToolDefinition = {
  name: 'wps_excel_update_chart',
  description: ` Update the properties of an Excel chart, including title, colours, legend and data labels.

Use for:
- "Change the chart title to Sales report" -> updates title
- "Hide the legend" -> sets show_legend: false
- "Show data labels" -> sets show_data_labels: true
- "Change the chart to a line chart" -> sets chart_type: line

Note: create the chart with wps_excel_create_chart first, or give the name or index of an existing chart `,
  category: ToolCategory.SPREADSHEET,
  inputSchema: {
    type: 'object',
    properties: {
      chart_index: {
        type: 'number',
        description: 'Chart index (starting from 1). Use this or chart_name',
      },
      chart_name: {
        type: 'string',
        description: 'Chart name. Use this or chart_index',
      },
      title: {
        type: 'string',
        description: 'New chart title',
      },
      chart_type: {
        type: 'string',
        description: 'Change the chart type',
        enum: Object.values(ChartType),
      },
      show_legend: {
        type: 'boolean',
        description: 'Whether to show the legend',
      },
      legend_position: {
        type: 'string',
        description: 'Legend position: bottom, top, left, right',
        enum: ['bottom', 'top', 'left', 'right'],
      },
      show_data_labels: {
        type: 'boolean',
        description: 'Whether to show data labels',
      },
      data_range: {
        type: 'string',
        description: 'Change the source data range',
      },
      colors: {
        type: 'array',
        description: 'Array of series colours, such as ["#FF0000", "#00FF00", "#0000FF"]',
        items: {
          type: 'string',
        },
      },
      sheet: {
        type: 'string',
        description: 'Name of the worksheet that contains the chart',
      },
    },
    required: [],
  },
};

export const updateChartHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const {
    chart_index,
    chart_name,
    title,
    chart_type,
    show_legend,
    legend_position,
    show_data_labels,
    data_range,
    colors,
    sheet,
  } = args as {
    chart_index?: number;
    chart_name?: string;
    title?: string;
    chart_type?: ChartType;
    show_legend?: boolean;
    legend_position?: 'bottom' | 'top' | 'left' | 'right';
    show_data_labels?: boolean;
    data_range?: string;
    colors?: string[];
    sheet?: string;
  };

  // A chart index or name is required
  if (chart_index === undefined && !chart_name) {
    return {
      id: uuidv4(),
      success: false,
      content: [
        {
          type: 'text',
          text: 'Specify the target chart with chart_index or chart_name',
        },
      ],
      error: 'No target chart specified',
    };
  }

  // Validate the chart type (if given)
  if (chart_type) {
    const validChartTypes = Object.values(ChartType);
    if (!validChartTypes.includes(chart_type)) {
      return {
        id: uuidv4(),
        success: false,
        content: [
          {
            type: 'text',
            text: ` Unsupported chart type: ${chart_type}\nSupported types: ${validChartTypes.join(', ')}`,
          },
        ],
        error: 'Invalid chart type',
      };
    }
  }

  // Validate the colour format
  if (colors && colors.length > 0) {
    const colorRegex = /^#([0-9A-Fa-f]{6}|[0-9A-Fa-f]{3})$/;
    const invalidColors = colors.filter((c) => !colorRegex.test(c));
    if (invalidColors.length > 0) {
      return {
        id: uuidv4(),
        success: false,
        content: [
          {
            type: 'text',
            text: ` Invalid colour format, use hexadecimal such as #FF0000. Invalid colours: ${invalidColors.join(', ')}`,
          },
        ],
        error: 'Invalid colour format',
      };
    }
  }

  try {
    // Build the update parameters
    const updateParams: Record<string, unknown> = {
      chartIndex: chart_index,
      chartName: chart_name,
      sheet,
    };

    // Only add the properties that change
    if (title !== undefined) updateParams.title = title;
    if (chart_type !== undefined) {
      updateParams.chartType = CHART_TYPE_MAP[chart_type];
      updateParams.chartTypeName = chart_type;
    }
    if (show_legend !== undefined) updateParams.showLegend = show_legend;
    if (legend_position !== undefined) updateParams.legendPosition = legend_position;
    if (show_data_labels !== undefined) updateParams.showDataLabels = show_data_labels;
    if (data_range !== undefined) updateParams.dataRange = data_range;
    if (colors !== undefined) updateParams.colors = colors;

    const response = await wpsClient.executeMethod<{
      chartName: string;
      updatedProperties: string[];
    }>(
      'updateChart',
      updateParams,
      WpsAppType.SPREADSHEET
    );

    if (!response.success || !response.data) {
      return {
        id: uuidv4(),
        success: false,
        content: [
          { type: 'text', text: ` Failed to update the chart: ${response.error || 'unknown error'}` },
        ],
        error: response.error,
      };
    }

    const result = response.data;

    return {
      id: uuidv4(),
      success: true,
      content: [
        {
          type: 'text',
          text: ` Chart updated!
Chart name: ${result.chartName}
Updated properties: ${result.updatedProperties.join(', ')}`,
        },
      ],
    };
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Error updating the chart: ${errMsg}` }],
      error: errMsg,
    };
  }
};

// ==================== 3. Export a chart as an image ====================

/**
 * Exports a chart as an image
 *
 * Calls the native WPS Chart.Export(FileName, FilterName):
 * - The simplest and most reliable export
 * - No clipboard, and no distortion from PDF or screenshots
 *
 * Counterpart of wps_ppt_export_slide_as_image (upstream Issue #15),
 * avoids the distortion of converting to images with Python.
 */
export const exportChartAsImageDefinition: ToolDefinition = {
  name: 'wps_excel_export_chart_as_image',
  description: ` Export a chart from a worksheet as an image (PNG/JPG/JPEG/GIF/BMP).

Calls the native WPS Chart.Export(FileName, FilterName) interface, which is simple and reliable,
and pixel-accurate. This avoids the layout, font and axis distortion of going through PDF + pdf2image.

Supported format (FilterName) values:
- PNG (default, recommended for screenshots and lossless display)
- JPG / JPEG (handled by the JPG filter, smaller files)
- GIF (256 colours, suits simple graphics)
- BMP (uncompressed, largest files)

Use for:
- "Export Chart 1 on Sheet1 as PNG"
- "Export the sales analysis column chart for me"
- "Save the chart as a high-resolution image for a report"

Notes:
- outputPath must be an absolute path
- chartName is usually "Chart 1". Get it from the result of wps_excel_create_chart or from the WPS window
- macOS : export to a folder you can write to, such as ~/Downloads, to avoid sandbox permission errors `,
  category: ToolCategory.SPREADSHEET,
  inputSchema: {
    type: 'object',
    properties: {
      chartName: {
        type: 'string',
        description: 'Chart name (such as "Chart 1")',
      },
      outputPath: {
        type: 'string',
        description: 'Absolute path of the output image (such as /Users/xxx/Downloads/chart1.png)',
      },
      format: {
        type: 'string',
        enum: ['PNG', 'JPG', 'JPEG', 'GIF', 'BMP'],
        description: 'Image format, default PNG',
      },
      sheet: {
        type: 'string',
        description: 'Worksheet name. Defaults to the active worksheet',
      },
    },
    required: ['chartName', 'outputPath'],
  },
};

export const exportChartAsImageHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { chartName, outputPath, format, sheet } = args as {
    chartName: string;
    outputPath: string;
    format?: string;
    sheet?: string;
  };

  // Normalise format: JPEG is handled as JPG in WPS COM (same as the PPT tool)
  const rawFormat = (format || 'PNG').toUpperCase();
  const filterName = rawFormat === 'JPEG' ? 'JPG' : rawFormat;

  try {
    const response = await wpsClient.executeMethod<{
      success: boolean;
      message?: string;
      chartName?: string;
      outputPath?: string;
      format?: string;
    }>(
      'exportChartAsImage',
      {
        chartName,
        outputPath,
        // Cross-platform parameters: both path and outputPath are accepted on macOS and Windows
        path: outputPath,
        format: filterName,
        sheet,
      },
      WpsAppType.SPREADSHEET
    );

    if (response.success) {
      const text =
        ` Chart exported as an image!\n` +
        ` Charts: ${chartName}\n` +
        ` Format: ${filterName}\n` +
        ` Output path: ${outputPath}` +
        (sheet ? `\n Worksheet: ${sheet}` : '');

      return {
        id: uuidv4(),
        success: true,
        content: [{ type: 'text', text }],
      };
    } else {
      return {
        id: uuidv4(),
        success: false,
        content: [{ type: 'text', text: ` Failed to export the chart as an image: ${response.error}` }],
        error: response.error,
      };
    }
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Error exporting the chart as an image: ${errMsg}` }],
      error: errMsg,
    };
  }
};

// ==================== 4. Export a range as an image ====================

/**
 * Exports a range as an image
 *
 * Method: Range.CopyPicture + temporary ChartObject + Chart.Paste + Chart.Export:
 * 1. range.CopyPicture(xlScreen=1, xlBitmap=2) copy the range to the clipboard as a bitmap
 * 2. sheet.ChartObjects.Add(0, 0, range.Width, range.Height) create a temporary chart of the same size
 * 3. tempChart.Chart.Paste() paste the clipboard bitmap into the chart
 * 4. tempChart.Chart.Export(outputPath, format) Export a chart as an image
 * 5. tempChart.Delete() remove the temporary chart
 *
 * Note: may fail in headless mode or on a clipboard conflict in some WPS versions, so the handler needs try/catch and cleanup.
 */
export const exportRangeAsImageDefinition: ToolDefinition = {
  name: 'wps_excel_export_range_as_image',
  description: ` Export a range of a worksheet as an image (PNG/JPG/JPEG/GIF/BMP).

How it works (temporary chart method):
1. Range.CopyPicture copies the range to the clipboard as a bitmap
2. Insert a temporary, same-size ChartObject
3. Chart.Paste paste the clipboard bitmap into the chart
4. Chart.Export Export a chart as an image
5. Delete the temporary chart

Result: reproduces the cell content, fonts, borders, merged cells and background colours,
and avoids the layout distortion of going through PDF + pdf2image.

Supported format values:
- PNG (default) / JPG / JPEG / GIF / BMP (JPEG is treated as JPG)

Use for:
- "Export the A1:F20 table as PNG"
- "Export this month sales table as an image for a report"
- "Save this data area as an image to paste into PPT"

Notes:
- outputPath must be an absolute path
- This method relies on the clipboard and may fail when run concurrently or headless. The handler cleans up the temporary chart and rolls back on errors
- range must be a valid A1 range (such as "A1:F20"). Named ranges are not supported `,
  category: ToolCategory.SPREADSHEET,
  inputSchema: {
    type: 'object',
    properties: {
      range: {
        type: 'string',
        description: 'Range address (such as "A1:F20")',
      },
      outputPath: {
        type: 'string',
        description: 'Absolute path of the output image (such as /Users/xxx/Downloads/range.png)',
      },
      format: {
        type: 'string',
        enum: ['PNG', 'JPG', 'JPEG', 'GIF', 'BMP'],
        description: 'Image format, default PNG',
      },
      sheet: {
        type: 'string',
        description: 'Worksheet name. Defaults to the active worksheet',
      },
    },
    required: ['range', 'outputPath'],
  },
};

export const exportRangeAsImageHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { range, outputPath, format, sheet } = args as {
    range: string;
    outputPath: string;
    format?: string;
    sheet?: string;
  };

  // Validate the range (same as createChart)
  if (!range || !/^[A-Z]+[0-9]+(:[A-Z]+[0-9]+)?$/i.test(range)) {
    return {
      id: uuidv4(),
      success: false,
      content: [
        {
          type: 'text',
          text: ` Invalid range, it should look like A1:F20. Received: ${range}`,
        },
      ],
      error: 'Invalid range',
    };
  }

  // Normalise format: JPEG → JPG
  const rawFormat = (format || 'PNG').toUpperCase();
  const filterName = rawFormat === 'JPEG' ? 'JPG' : rawFormat;

  try {
    const response = await wpsClient.executeMethod<{
      success: boolean;
      message?: string;
      range?: string;
      outputPath?: string;
      format?: string;
    }>(
      'exportRangeAsImage',
      {
        range,
        outputPath,
        // Cross-platform parameters: both path and outputPath are accepted on macOS and Windows
        path: outputPath,
        format: filterName,
        sheet,
      },
      WpsAppType.SPREADSHEET
    );

    if (response.success) {
      const text =
        ` Range exported as an image!\n` +
        ` Range: ${range}\n` +
        ` Format: ${filterName}\n` +
        ` Output path: ${outputPath}` +
        (sheet ? `\n Worksheet: ${sheet}` : '');

      return {
        id: uuidv4(),
        success: true,
        content: [{ type: 'text', text }],
      };
    } else {
      return {
        id: uuidv4(),
        success: false,
        content: [{ type: 'text', text: ` Failed to export the range as an image: ${response.error}` }],
        error: response.error,
      };
    }
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Error exporting the range as an image: ${errMsg}` }],
      error: errMsg,
    };
  }
};

/**
 * Export all chart Tools
 */
export const chartTools: RegisteredTool[] = [
  { definition: createChartDefinition, handler: createChartHandler },
  { definition: updateChartDefinition, handler: updateChartHandler },
  { definition: exportChartAsImageDefinition, handler: exportChartAsImageHandler },
  { definition: exportRangeAsImageDefinition, handler: exportRangeAsImageHandler },
];

export default chartTools;
