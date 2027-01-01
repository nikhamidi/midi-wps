/**
 * Input: pivot table tool parameters
 * Output: pivot table create and update results
 * Pos: Excel pivot table tools. If you change this file, update this header and the README in its folder.
 * Excel pivot table tools - data analysis
 * Pivot tables are the main way to summarise and analyse data
 *
 * Contains:
 * - wps_excel_create_pivot_table: Create a pivot table
 * - wps_excel_update_pivot_table: update the pivot table settings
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
 * Value field aggregation types
 * The most common pivot table aggregations
 */
type AggregationType = 'SUM' | 'COUNT' | 'AVERAGE' | 'MAX' | 'MIN';

/**
 * Pivot table value field settings
 */
interface PivotValueField {
  /** Field name/column name */
  field: string;
  /** Aggregation */
  aggregation: AggregationType;
  /** Custom display name (optional) */
  displayName?: string;
}

/**
 * Pivot table settings
 */
interface PivotTableConfig {
  /** Source data range, such as "A1:E100" or "Sheet1!A1:E100" */
  sourceRange: string;
  /** Pivot table location, such as "G1", the top-left cell */
  destinationCell: string;
  /** Row field names, used as row labels */
  rowFields: string[];
  /** Column field names (optional), used as column labels. No column groups if left out */
  columnFields?: string[];
  /** Value field settings, which decide what is summarised */
  valueFields: PivotValueField[];
  /** Filter field names (optional), shown above the pivot table */
  filterFields?: string[];
  /** Pivot table name (optional), generated if left out */
  tableName?: string;
  /** Target worksheet name (optional), defaults to the current worksheet */
  destinationSheet?: string;
}

/**
 * Tool definition for creating a pivot table
 * The main entry point for data analysis, for requests like "summarise this data for me"
 */
export const createPivotTableDefinition: ToolDefinition = {
  name: 'wps_excel_create_pivot_table',
  description: ` Create an Excel pivot table to summarise and analyse data.

Use for:
- "Total sales by department" -> row field = Department, value field = Sales (SUM)
- "Quantity by month and product" -> row field = Month, column field = Product, value field = Quantity (SUM)
- "Count the orders in each region" -> row field = Region, value field = Order number (COUNT)

Notes:
- sourceRange must include the header row
- rowFields, columnFields and valueFields: each field must be a column name in the header
- The pivot table grows right and down from destinationCell `,
  category: ToolCategory.SPREADSHEET,
  inputSchema: {
    type: 'object',
    properties: {
      sourceRange: {
        type: 'string',
        description: 'Source data range, such as "A1:E100". Must include the header row, with no empty rows',
      },
      destinationCell: {
        type: 'string',
        description: 'Pivot table location (top-left cell), such as "G1", "H5"',
      },
      rowFields: {
        type: 'array',
        description: 'Row field names, such as ["Department", "Employee"]. They become the row labels',
        items: {
          type: 'string',
        },
      },
      columnFields: {
        type: 'array',
        description: 'Column field names (optional), such as ["Month"]. They become the column labels',
        items: {
          type: 'string',
        },
      },
      valueFields: {
        type: 'array',
        description: 'Value field settings. Each has field (name) and aggregation (:SUM/COUNT/AVERAGE/MAX/MIN)',
        items: {
          type: 'object',
          properties: {
            field: {
              type: 'string',
              description: 'Field name/column name',
            },
            aggregation: {
              type: 'string',
              description: 'Aggregation: SUM, COUNT, AVERAGE, MAX, MIN (minimum)',
              enum: ['SUM', 'COUNT', 'AVERAGE', 'MAX', 'MIN'],
            },
          },
          required: ['field', 'aggregation'],
        },
      },
      filterFields: {
        type: 'array',
        description: 'Filter field names (optional). They appear above the pivot table as filters',
        items: {
          type: 'string',
        },
      },
      tableName: {
        type: 'string',
        description: 'Pivot table name (optional). Generated if left out',
      },
      destinationSheet: {
        type: 'string',
        description: 'Target worksheet name (optional). Defaults to the current worksheet',
      },
    },
    required: ['sourceRange', 'destinationCell', 'rowFields', 'valueFields'],
  },
};

/**
 * Create pivot table Handler
 */
export const createPivotTableHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const config = args as unknown as PivotTableConfig;

  // Validate the required arguments
  if (!config.sourceRange || config.sourceRange.trim() === '') {
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: 'The source range (sourceRange) cannot be empty' }],
      error: 'Invalid argument: sourceRange is empty',
    };
  }

  if (!config.destinationCell || config.destinationCell.trim() === '') {
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: 'The location (destinationCell) cannot be empty' }],
      error: 'Invalid argument: destinationCell is empty',
    };
  }

  if (!config.rowFields || config.rowFields.length === 0) {
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: 'At least one row field (rowFields) is required' }],
      error: 'Invalid argument: rowFields is empty',
    };
  }

  if (!config.valueFields || config.valueFields.length === 0) {
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: 'At least one value field (valueFields) is required' }],
      error: 'Invalid argument: valueFields is empty',
    };
  }

  // Validate the aggregation type
  const validAggregations: AggregationType[] = ['SUM', 'COUNT', 'AVERAGE', 'MAX', 'MIN'];
  for (const vf of config.valueFields) {
    if (!vf.field || vf.field.trim() === '') {
      return {
        id: uuidv4(),
        success: false,
        content: [{ type: 'text', text: 'The field of a value field cannot be empty. Specify the field to summarise' }],
        error: 'Invalid argument: a field in valueFields is empty',
      };
    }
    if (!vf.aggregation || !validAggregations.includes(vf.aggregation)) {
      return {
        id: uuidv4(),
        success: false,
        content: [{
          type: 'text',
          text: ` aggregation must be one of ${validAggregations.join('/')}. "${vf.aggregation}" is invalid `
        }],
        error: 'Invalid argument: aggregation is invalid',
      };
    }
  }

  try {
    const response = await wpsClient.executeMethod<{
      success: boolean;
      pivotTableName: string;
      location: string;
      rowCount: number;
      columnCount: number;
    }>(
      'createPivotTable',
      {
        sourceRange: config.sourceRange.trim(),
        destinationCell: config.destinationCell.trim(),
        destinationSheet: config.destinationSheet,
        rowFields: config.rowFields,
        columnFields: config.columnFields || [],
        valueFields: config.valueFields,
        filterFields: config.filterFields || [],
        tableName: config.tableName,
      },
      WpsAppType.SPREADSHEET
    );

    if (response.success && response.data) {
      const result = response.data;
      return {
        id: uuidv4(),
        success: true,
        content: [
          {
            type: 'text',
            text: ` Pivot table created!

Pivot table name: ${result.pivotTableName}
Location: ${result.location}
Size: ${result.rowCount} rows x ${result.columnCount} columns

Settings:
- Source data: ${config.sourceRange}
- Row fields: ${config.rowFields.join(', ')}
- Column fields: ${config.columnFields?.join(', ') || 'none'}
- Value fields: ${config.valueFields.map(v => `${v.field}(${v.aggregation})`).join(', ')}
- Filter fields: ${config.filterFields?.join(', ') || 'none'}`,
          },
        ],
      };
    } else {
      return {
        id: uuidv4(),
        success: false,
        content: [{ type: 'text', text: ` Failed to create the pivot table: ${response.error}` }],
        error: response.error,
      };
    }
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Error creating the pivot table: ${errMsg}` }],
      error: errMsg,
    };
  }
};

/**
 * Tool definition for updating a pivot table
 * Pivot tables often need changes after they are created
 */
export const updatePivotTableDefinition: ToolDefinition = {
  name: 'wps_excel_update_pivot_table',
  description: ` Update an existing pivot table: add or remove fields, change the aggregation and more.

Use for:
- "Add a filter to the pivot table" -> use addFilterFields
- "Change sales to an average" -> use updateValueFields
- "Remove the Month column field" -> use removeColumnFields
- "Refresh the pivot table" -> use refresh=true

Supported operations:
- Add or remove row fields
- Add or remove column fields
- Add, remove or update value fields
- Add or remove filter fields
- Refresh the data `,
  category: ToolCategory.SPREADSHEET,
  inputSchema: {
    type: 'object',
    properties: {
      pivotTableName: {
        type: 'string',
        description: 'Pivot table name. If unsure, check the worksheet with another tool first',
      },
      pivotTableCell: {
        type: 'string',
        description: 'Address of any cell in the pivot table (optional). Ignored if pivotTableName is given',
      },
      addRowFields: {
        type: 'array',
        description: 'Row field names to add',
        items: { type: 'string' },
      },
      removeRowFields: {
        type: 'array',
        description: 'Row field names to remove',
        items: { type: 'string' },
      },
      addColumnFields: {
        type: 'array',
        description: 'Column field names to add',
        items: { type: 'string' },
      },
      removeColumnFields: {
        type: 'array',
        description: 'Column field names to remove',
        items: { type: 'string' },
      },
      addValueFields: {
        type: 'array',
        description: 'Value field settings to add',
        items: {
          type: 'object',
          properties: {
            field: { type: 'string', description: 'Field name' },
            aggregation: {
              type: 'string',
              description: 'Aggregation',
              enum: ['SUM', 'COUNT', 'AVERAGE', 'MAX', 'MIN'],
            },
          },
          required: ['field', 'aggregation'],
        },
      },
      removeValueFields: {
        type: 'array',
        description: 'Value field names to remove',
        items: { type: 'string' },
      },
      updateValueFields: {
        type: 'array',
        description: 'Value field settings to update (change the aggregation)',
        items: {
          type: 'object',
          properties: {
            field: { type: 'string', description: 'Field name' },
            aggregation: {
              type: 'string',
              description: 'New aggregation',
              enum: ['SUM', 'COUNT', 'AVERAGE', 'MAX', 'MIN'],
            },
          },
          required: ['field', 'aggregation'],
        },
      },
      addFilterFields: {
        type: 'array',
        description: 'Filter field names to add',
        items: { type: 'string' },
      },
      removeFilterFields: {
        type: 'array',
        description: 'Filter field names to remove',
        items: { type: 'string' },
      },
      refresh: {
        type: 'boolean',
        description: 'Whether to refresh the pivot table (use when the source data changed)',
      },
    },
    required: [],
  },
};

/**
 * Update pivot table Handler
 */
export const updatePivotTableHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const {
    pivotTableName,
    pivotTableCell,
    addRowFields,
    removeRowFields,
    addColumnFields,
    removeColumnFields,
    addValueFields,
    removeValueFields,
    updateValueFields,
    addFilterFields,
    removeFilterFields,
    refresh,
  } = args as {
    pivotTableName?: string;
    pivotTableCell?: string;
    addRowFields?: string[];
    removeRowFields?: string[];
    addColumnFields?: string[];
    removeColumnFields?: string[];
    addValueFields?: PivotValueField[];
    removeValueFields?: string[];
    updateValueFields?: PivotValueField[];
    addFilterFields?: string[];
    removeFilterFields?: string[];
    refresh?: boolean;
  };

  // At least one way to find the pivot table is needed
  if (!pivotTableName && !pivotTableCell) {
    return {
      id: uuidv4(),
      success: false,
      content: [{
        type: 'text',
        text: 'Specify the target pivot table with pivotTableName or pivotTableCell'
      }],
      error: 'Invalid argument: no pivot table specified',
    };
  }

  // Check that there is something to do
  const hasOperations =
    (addRowFields && addRowFields.length > 0) ||
    (removeRowFields && removeRowFields.length > 0) ||
    (addColumnFields && addColumnFields.length > 0) ||
    (removeColumnFields && removeColumnFields.length > 0) ||
    (addValueFields && addValueFields.length > 0) ||
    (removeValueFields && removeValueFields.length > 0) ||
    (updateValueFields && updateValueFields.length > 0) ||
    (addFilterFields && addFilterFields.length > 0) ||
    (removeFilterFields && removeFilterFields.length > 0) ||
    refresh === true;

  if (!hasOperations) {
    return {
      id: uuidv4(),
      success: false,
      content: [{
        type: 'text',
        text: 'No changes were given. Specify at least one update'
      }],
      error: 'Invalid argument: nothing to do',
    };
  }

  // Validate the aggregation type of value fields
  const validAggregations: AggregationType[] = ['SUM', 'COUNT', 'AVERAGE', 'MAX', 'MIN'];
  const validateValueFields = (fields: PivotValueField[] | undefined, fieldName: string): ToolCallResult | null => {
    if (!fields) return null;
    for (const vf of fields) {
      if (!vf.field || vf.field.trim() === '') {
        return {
          id: uuidv4(),
          success: false,
          content: [{ type: 'text', text: `${fieldName}: field cannot be empty ` }],
          error: ` Invalid argument: a field in ${fieldName} is empty `,
        };
      }
      if (!vf.aggregation || !validAggregations.includes(vf.aggregation)) {
        return {
          id: uuidv4(),
          success: false,
          content: [{
            type: 'text',
            text: `${fieldName}: aggregation must be one of ${validAggregations.join('/')}`
          }],
          error: ` Invalid argument: aggregation in ${fieldName} is invalid `,
        };
      }
    }
    return null;
  };

  const addValueFieldsError = validateValueFields(addValueFields, 'addValueFields');
  if (addValueFieldsError) return addValueFieldsError;

  const updateValueFieldsError = validateValueFields(updateValueFields, 'updateValueFields');
  if (updateValueFieldsError) return updateValueFieldsError;

  try {
    const response = await wpsClient.executeMethod<{
      success: boolean;
      pivotTableName: string;
      operations: Array<{
        operation: string;
        success: boolean;
        message: string;
      }>;
    }>(
      'updatePivotTable',
      {
        pivotTableName: pivotTableName?.trim(),
        pivotTableCell: pivotTableCell?.trim(),
        addRowFields: addRowFields || [],
        removeRowFields: removeRowFields || [],
        addColumnFields: addColumnFields || [],
        removeColumnFields: removeColumnFields || [],
        addValueFields: addValueFields || [],
        removeValueFields: removeValueFields || [],
        updateValueFields: updateValueFields || [],
        addFilterFields: addFilterFields || [],
        removeFilterFields: removeFilterFields || [],
        refresh: refresh || false,
      },
      WpsAppType.SPREADSHEET
    );

    if (response.success && response.data) {
      const result = response.data;
      let output = ` Pivot table "${result.pivotTableName}" updated!\n\nResults:\n`;

      for (const op of result.operations) {
        const status = op.success ? 'success' : 'failed';
        output += `- ${op.operation}: ${status} - ${op.message}\n`;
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
        content: [{ type: 'text', text: ` Failed to update the pivot table: ${response.error}` }],
        error: response.error,
      };
    }
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Error updating the pivot table: ${errMsg}` }],
      error: errMsg,
    };
  }
};

/**
 * Export all pivot table Tools
 * Grouped for registration
 */
export const pivotTools: RegisteredTool[] = [
  { definition: createPivotTableDefinition, handler: createPivotTableHandler },
  { definition: updatePivotTableDefinition, handler: updatePivotTableHandler },
];

export default pivotTools;
