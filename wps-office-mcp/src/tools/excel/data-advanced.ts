/**
 * Input: advanced data tool parameters
 * Output: data processing results
 * Pos: Excel advanced data tools. If you change this file, update this header and the README in its folder.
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
 * Auto filter
 */
export const autoFilterDefinition: ToolDefinition = {
  name: 'wps_excel_auto_filter',
  description: 'Apply an auto filter to an Excel range.',
  category: ToolCategory.SPREADSHEET,
  inputSchema: {
    type: 'object',
    properties: {
      range: { type: 'string', description: 'Filter range, such as A1:D100' },
      column: { type: 'string', description: 'Filter column' },
      criteria: { type: 'string', description: 'Filter criteria' },
      sheet: { type: 'string', description: 'Worksheet name' },
    },
    required: ['range'],
  },
};

export const autoFilterHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { range, column, criteria, sheet } = args as {
    range: string; column?: string; criteria?: string; sheet?: string;
  };
  try {
    const response = await wpsClient.executeMethod<{ message: string }>(
      'autoFilter',
      { range, column, criteria, sheet },
      WpsAppType.SPREADSHEET
    );
    if (!response.success) {
      return { id: uuidv4(), success: false, content: [{ type: 'text', text: ` Auto filter failed: ${response.error}` }], error: response.error };
    }
    return { id: uuidv4(), success: true, content: [{ type: 'text', text: ` Auto filter applied: ${range}${column ? ', column: ' + column : ''}${criteria ? ', criteria: ' + criteria : ''}` }] };
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return { id: uuidv4(), success: false, content: [{ type: 'text', text: ` Auto filter error: ${errMsg}` }], error: errMsg };
  }
};

/**
 * Copy a range
 */
export const copyRangeDefinition: ToolDefinition = {
  name: 'wps_excel_copy_range',
  description: 'Copy an Excel range to a target location.',
  category: ToolCategory.SPREADSHEET,
  inputSchema: {
    type: 'object',
    properties: {
      source: { type: 'string', description: 'Source range, such as A1:C10' },
      destination: { type: 'string', description: 'Target location, such as E1' },
      sheet: { type: 'string', description: 'Worksheet name' },
    },
    required: ['source', 'destination'],
  },
};

export const copyRangeHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { source, destination, sheet } = args as {
    source: string; destination: string; sheet?: string;
  };
  try {
    const response = await wpsClient.executeMethod<{ message: string }>(
      'copyRange',
      { source, destination, sheet },
      WpsAppType.SPREADSHEET
    );
    if (!response.success) {
      return { id: uuidv4(), success: false, content: [{ type: 'text', text: ` Failed to copy the range: ${response.error}` }], error: response.error };
    }
    return { id: uuidv4(), success: true, content: [{ type: 'text', text: ` Copied ${source} to ${destination}` }] };
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return { id: uuidv4(), success: false, content: [{ type: 'text', text: ` Error copying the range: ${errMsg}` }], error: errMsg };
  }
};

/**
 * Paste a range
 */
export const pasteRangeDefinition: ToolDefinition = {
  name: 'wps_excel_paste_range',
  description: 'Paste copied content at a given location.',
  category: ToolCategory.SPREADSHEET,
  inputSchema: {
    type: 'object',
    properties: {
      destination: { type: 'string', description: 'Target location, such as E1' },
      pasteType: {
        type: 'string',
        description: 'Paste type',
        enum: ['all', 'values', 'formats', 'formulas'],
      },
      sheet: { type: 'string', description: 'Worksheet name' },
    },
    required: ['destination'],
  },
};

export const pasteRangeHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { destination, pasteType, sheet } = args as {
    destination: string; pasteType?: string; sheet?: string;
  };
  try {
    const response = await wpsClient.executeMethod<{ message: string }>(
      'pasteRange',
      { destination, pasteType: pasteType || 'all', sheet },
      WpsAppType.SPREADSHEET
    );
    if (!response.success) {
      return { id: uuidv4(), success: false, content: [{ type: 'text', text: ` Paste failed: ${response.error}` }], error: response.error };
    }
    return { id: uuidv4(), success: true, content: [{ type: 'text', text: ` Pasted at ${destination}, type: ${pasteType || 'all'}` }] };
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return { id: uuidv4(), success: false, content: [{ type: 'text', text: ` Paste error: ${errMsg}` }], error: errMsg };
  }
};

/**
 * Fill a series
 */
export const fillSeriesDefinition: ToolDefinition = {
  name: 'wps_excel_fill_series',
  description: 'Fill a series automatically.',
  category: ToolCategory.SPREADSHEET,
  inputSchema: {
    type: 'object',
    properties: {
      range: { type: 'string', description: 'Fill range, such as A1:A10' },
      direction: { type: 'string', description: 'Fill direction', enum: ['down', 'right', 'up', 'left'] },
      type: { type: 'string', description: 'Fill type', enum: ['linear', 'growth', 'date', 'auto'] },
      step: { type: 'number', description: 'Step value' },
      sheet: { type: 'string', description: 'Worksheet name' },
    },
    required: ['range'],
  },
};

export const fillSeriesHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { range, direction, type, step, sheet } = args as {
    range: string; direction?: string; type?: string; step?: number; sheet?: string;
  };
  try {
    const response = await wpsClient.executeMethod<{ message: string }>(
      'fillSeries',
      { range, direction: direction || 'down', type: type || 'auto', step, sheet },
      WpsAppType.SPREADSHEET
    );
    if (!response.success) {
      return { id: uuidv4(), success: false, content: [{ type: 'text', text: ` Failed to fill the series: ${response.error}` }], error: response.error };
    }
    return { id: uuidv4(), success: true, content: [{ type: 'text', text: ` Series filled: ${range}, direction: ${direction || 'down'}` }] };
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return { id: uuidv4(), success: false, content: [{ type: 'text', text: ` Error filling the series: ${errMsg}` }], error: errMsg };
  }
};

/**
 * Transpose data
 */
export const transposeDefinition: ToolDefinition = {
  name: 'wps_excel_transpose',
  description: 'Transpose data (swap rows and columns).',
  category: ToolCategory.SPREADSHEET,
  inputSchema: {
    type: 'object',
    properties: {
      source: { type: 'string', description: 'Source range, such as A1:C3' },
      destination: { type: 'string', description: 'Target location, such as E1' },
      sheet: { type: 'string', description: 'Worksheet name' },
    },
    required: ['source', 'destination'],
  },
};

export const transposeHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { source, destination, sheet } = args as {
    source: string; destination: string; sheet?: string;
  };
  try {
    const response = await wpsClient.executeMethod<{ message: string }>(
      'transpose',
      { source, destination, sheet },
      WpsAppType.SPREADSHEET
    );
    if (!response.success) {
      return { id: uuidv4(), success: false, content: [{ type: 'text', text: ` Transpose failed: ${response.error}` }], error: response.error };
    }
    return { id: uuidv4(), success: true, content: [{ type: 'text', text: ` Data transposed: ${source} → ${destination}` }] };
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return { id: uuidv4(), success: false, content: [{ type: 'text', text: ` Transpose error: ${errMsg}` }], error: errMsg };
  }
};

/**
 * Text to columns
 */
export const textToColumnsDefinition: ToolDefinition = {
  name: 'wps_excel_text_to_columns',
  description: 'Split text into columns by delimiter.',
  category: ToolCategory.SPREADSHEET,
  inputSchema: {
    type: 'object',
    properties: {
      range: { type: 'string', description: 'Range to split, such as A1:A100' },
      delimiter: { type: 'string', description: 'Delimiter, comma by default' },
      sheet: { type: 'string', description: 'Worksheet name' },
    },
    required: ['range'],
  },
};

export const textToColumnsHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { range, delimiter, sheet } = args as {
    range: string; delimiter?: string; sheet?: string;
  };
  try {
    const response = await wpsClient.executeMethod<{ message: string }>(
      'textToColumns',
      { range, delimiter: delimiter || ',', sheet },
      WpsAppType.SPREADSHEET
    );
    if (!response.success) {
      return { id: uuidv4(), success: false, content: [{ type: 'text', text: ` Text to columns failed: ${response.error}` }], error: response.error };
    }
    return { id: uuidv4(), success: true, content: [{ type: 'text', text: ` Text split into columns: ${range}, delimiter: "${delimiter || ','}"` }] };
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return { id: uuidv4(), success: false, content: [{ type: 'text', text: ` Text to columns error: ${errMsg}` }], error: errMsg };
  }
};

/**
 * Subtotals
 */
export const subtotalDefinition: ToolDefinition = {
  name: 'wps_excel_subtotal',
  description: 'Create subtotals.',
  category: ToolCategory.SPREADSHEET,
  inputSchema: {
    type: 'object',
    properties: {
      range: { type: 'string', description: 'Data range, such as A1:D100' },
      groupBy: { type: 'string', description: 'Group by column' },
      function: { type: 'string', description: 'Summary function', enum: ['sum', 'count', 'average', 'max', 'min'] },
      columns: {
        type: 'array',
        items: { type: 'string' },
        description: 'Columns to summarise',
      },
      sheet: { type: 'string', description: 'Worksheet name' },
    },
    required: ['range', 'groupBy', 'function', 'columns'],
  },
};

export const subtotalHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { range, groupBy, function: func, columns, sheet } = args as {
    range: string; groupBy: string; function: string; columns: string[]; sheet?: string;
  };
  try {
    const response = await wpsClient.executeMethod<{ message: string }>(
      'subtotal',
      { range, groupBy, function: func, columns, sheet },
      WpsAppType.SPREADSHEET
    );
    if (!response.success) {
      return { id: uuidv4(), success: false, content: [{ type: 'text', text: ` Subtotal failed: ${response.error}` }], error: response.error };
    }
    return { id: uuidv4(), success: true, content: [{ type: 'text', text: ` Subtotals created: grouped by ${groupBy}, ${func} of [${columns.join(', ')}]` }] };
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return { id: uuidv4(), success: false, content: [{ type: 'text', text: ` Subtotal error: ${errMsg}` }], error: errMsg };
  }
};

/**
 * Export all advanced data Tools
 */
export const dataAdvancedTools: RegisteredTool[] = [
  { definition: autoFilterDefinition, handler: autoFilterHandler },
  { definition: copyRangeDefinition, handler: copyRangeHandler },
  { definition: pasteRangeDefinition, handler: pasteRangeHandler },
  { definition: fillSeriesDefinition, handler: fillSeriesHandler },
  { definition: transposeDefinition, handler: transposeHandler },
  { definition: textToColumnsDefinition, handler: textToColumnsHandler },
  { definition: subtotalDefinition, handler: subtotalHandler },
];

export default dataAdvancedTools;
