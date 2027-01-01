/**
 * Input: formula tool parameters
 * Output: formula results and diagnostics
 * Pos: Excel formula tools. If you change this file, update this header and the README in its folder.
 * Excel formula tools
 * The key tools for users who do not know how to write a formula
 *
 * Contains:
 * - wps_excel_set_formula: set a formula in a cell
 * - wps_excel_generate_formula: generate a formula from natural language (core feature)
 * - wps_excel_diagnose_formula: Diagnose a formula error, explain the cause and suggest a fix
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
 * set a formula in a cell
 * Writes the generated formula to a cell
 */
export const setFormulaDefinition: ToolDefinition = {
  name: 'wps_excel_set_formula',
  description: 'Set an Excel formula in a cell. It must start with = and can use any built-in Excel function.',
  category: ToolCategory.SPREADSHEET,
  inputSchema: {
    type: 'object',
    properties: {
      range: {
        type: 'string',
        description: 'Target cell address, such as A1, B2:B10',
      },
      formula: {
        type: 'string',
        description: 'Excel formula, must start with =, such as =SUM(A1:A10), =VLOOKUP(A1,B:C,2,0)',
      },
      sheet: {
        type: 'string',
        description: 'Worksheet name. Defaults to the active worksheet',
      },
    },
    required: ['range', 'formula'],
  },
};

export const setFormulaHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { range, formula, sheet } = args as {
    range: string;
    formula: string;
    sheet?: string;
  };

  // The formula must start with =
  if (!formula.startsWith('=')) {
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: 'Invalid formula: it must start with =, such as =SUM(A1:A10)' }],
      error: 'Invalid formula: it must start with =',
    };
  }

  try {
    const response = await wpsClient.executeMethod(
      'setFormula',
      { range, formula, sheet },
      WpsAppType.SPREADSHEET
    );

    if (response.success) {
      return {
        id: uuidv4(),
        success: true,
        content: [
          {
            type: 'text',
            text: ` Formula set!\nCell: ${range}\nFormula: ${formula}\nResult: ${JSON.stringify(response.data)}`,
          },
        ],
      };
    } else {
      return {
        id: uuidv4(),
        success: false,
        content: [{ type: 'text', text: ` Failed to set the formula: ${response.error}` }],
        error: response.error,
      };
    }
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Error setting the formula: ${errMsg}` }],
      error: errMsg,
    };
  }
};

/**
 * Generate an Excel formula from natural language
 * Core feature: gets the worksheet context so the AI understands the table before writing a formula
 */
export const generateFormulaDefinition: ToolDefinition = {
  name: 'wps_excel_generate_formula',
  description: ` Generate an Excel formula from a natural-language description. This is the key tool for users who do not know how to write a formula.

Use for:
- User says "write me a formula to look up the price" -> generates VLOOKUP/XLOOKUP
- User says "if it is above 100, show Met" -> generates an IF formula
- User says "count the people in each department" -> generates COUNTIF
- User says "average this column" -> generates AVERAGE

This tool returns the context of the current worksheet, including headers and selection, so an accurate formula can be written. `,
  category: ToolCategory.SPREADSHEET,
  inputSchema: {
    type: 'object',
    properties: {
      description: {
        type: 'string',
        description: 'Description of the formula needed, such as "look up the price for a product name" or "add up column A""',
      },
      target_cell: {
        type: 'string',
        description: 'Target cell address, such as B2. Leave out to return the context for the user to confirm',
      },
    },
    required: ['description'],
  },
};

export const generateFormulaHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { description, target_cell } = args as {
    description: string;
    target_cell?: string;
  };

  try {
    // Get the worksheet context first, so the AI understands the table
    const contextResponse = await wpsClient.executeMethod<{
      workbookName: string;
      currentSheet: string;
      allSheets: string[];
      selectedCell: string;
      headers: Array<{ column: string; value: string }>;
      usedRangeAddress: string;
    }>('getContext', {}, WpsAppType.SPREADSHEET);

    if (!contextResponse.success || !contextResponse.data) {
      return {
        id: uuidv4(),
        success: false,
        content: [
          {
            type: 'text',
            text: 'Failed to get the worksheet context. Make sure WPS Spreadsheets is open with an active workbook',
          },
        ],
        error: 'Could not get the worksheet context',
      };
    }

    const context = contextResponse.data;

    // Return the context, so the AI can write the formula from it
    return {
      id: uuidv4(),
      success: true,
      content: [
        {
          type: 'text',
          text: ` Worksheet context:
Workbook: ${context.workbookName}
Current worksheet: ${context.currentSheet}
All worksheets: ${context.allSheets.join(', ')}
Current selection: ${context.selectedCell}
Data range: ${context.usedRangeAddress}
Headers:
${context.headers.map((h) => `  Column ${h.column}: ${h.value}`).join('\n')}

User request: ${description}
Target cell: ${target_cell || 'to be confirmed'}

Generate a formula from the context and the description, then call wps_excel_set_formula to write it. `,
        },
      ],
    };
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Error getting the context: ${errMsg}` }],
      error: errMsg,
    };
  }
};

/**
 * Diagnose a formula error
 * Analyses #REF!, #N/A, #VALUE! and other errors, with the cause and a suggested fix
 */
export const diagnoseFormulaDefinition: ToolDefinition = {
  name: 'wps_excel_diagnose_formula',
  description: ` Diagnose a formula error, explain the cause and suggest a fix.

Use for:
- User says "this formula gives an error"
- User says "what does #REF! mean?"
- User says "help me find what is wrong with this formula"

Errors it can diagnose:
- #REF! - refers to a cell that does not exist
- #N/A - the lookup found no match
- #VALUE! - wrong argument type
- #NAME? - wrong function name
- #DIV/0! - division by zero
- #NUM! - number problem
- #NULL! - empty intersection `,
  category: ToolCategory.SPREADSHEET,
  inputSchema: {
    type: 'object',
    properties: {
      cell: {
        type: 'string',
        description: 'Address of the cell with the error, such as A1, B2',
      },
    },
    required: ['cell'],
  },
};

export const diagnoseFormulaHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { cell } = args as { cell: string };

  try {
    const response = await wpsClient.executeMethod<{
      cell: string;
      formula: string;
      currentValue: unknown;
      errorType: string | null;
      diagnosis: string;
      suggestion: string;
      precedents: string[];
    }>('diagnoseFormula', { cell }, WpsAppType.SPREADSHEET);

    if (!response.success || !response.data) {
      return {
        id: uuidv4(),
        success: false,
        content: [{ type: 'text', text: ` Diagnosis failed: ${response.error}` }],
        error: response.error,
      };
    }

    const diagnosis = response.data;

    // No error
    if (!diagnosis.errorType) {
      return {
        id: uuidv4(),
        success: true,
        content: [
          {
            type: 'text',
            text: ` The formula in cell ${cell} has no errors!
Formulas: ${diagnosis.formula}
Result: ${JSON.stringify(diagnosis.currentValue)}`,
          },
        ],
      };
    }

    // There is an error, give a detailed diagnosis
    return {
      id: uuidv4(),
      success: true,
      content: [
        {
          type: 'text',
          text: ` Formula diagnosis:

Cell: ${diagnosis.cell}
Formulas: ${diagnosis.formula}
Error type: ${diagnosis.errorType}

Cause: ${diagnosis.diagnosis}

Suggested fix: ${diagnosis.suggestion}

Referenced cells: ${diagnosis.precedents.length > 0 ? diagnosis.precedents.join(', ') : 'none'}`,
        },
      ],
    };
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Error diagnosing the formula: ${errMsg}` }],
      error: errMsg,
    };
  }
};

/**
 * Export all formula Tools
 */

export const evaluateFormulaDefinition: ToolDefinition = {
  name: 'wps_excel_evaluate_formula',
  description: 'Calculate a formula and return the result',
  category: ToolCategory.SPREADSHEET,
  inputSchema: {
    type: 'object',
    properties: {
      formula: { type: 'string', description: 'Formula to calculate, such as =SUM(A1:A10)' },
      cell: { type: 'string', description: 'Target cell (optional), such as A1' },
    },
    required: ['formula'],
  },
};

export const evaluateFormulaHandler = async (args: Record<string, unknown>) => {
  const response = await wpsClient.executeMethod<{ success: boolean; result: unknown }>(
    'evaluateFormula', args, WpsAppType.SPREADSHEET // NOTE: macOS not implemented, Windows only
  );

  return { id: uuidv4(), success: response.success, content: [{ type: "text" as const, text: JSON.stringify(response.data) }] };
};

export const setPrintAreaDefinition: ToolDefinition = {
  name: 'wps_excel_set_print_area',
  description: 'Set the print area',
  category: ToolCategory.SPREADSHEET,
  inputSchema: {
    type: 'object',
    properties: { range: { type: 'string', description: 'Print area, such as A1:D20' } },
    required: ['range'],
  },
};

export const setPrintAreaHandler = async (args: Record<string, unknown>) => {
  const response = await wpsClient.executeMethod<{ success: boolean }>(
    'setPrintArea', args, WpsAppType.SPREADSHEET
  );

  return { id: uuidv4(), success: response.success, content: [{ type: "text" as const, text: response.success ? "Print area set" : "Failed to set the print area" }] };
};

export const zoomDefinition: ToolDefinition = {
  name: 'wps_excel_zoom',
  description: 'Set the worksheet zoom level',
  category: ToolCategory.SPREADSHEET,
  inputSchema: {
    type: 'object',
    properties: { percent: { type: 'number', description: 'Zoom percentage, such as 100' } },
    required: ['percent'],
  },
};

export const zoomHandler = async (args: Record<string, unknown>) => {
  const response = await wpsClient.executeMethod<{ success: boolean }>(
    'setZoom', args, WpsAppType.SPREADSHEET // NOTE: macOS not implemented, Windows only
  );

  return { id: uuidv4(), success: response.success, content: [{ type: "text" as const, text: response.success ? "Zoom set" : "Failed to set the zoom" }] };
};

export const formulaTools: RegisteredTool[] = [
  { definition: setFormulaDefinition, handler: setFormulaHandler },
  { definition: generateFormulaDefinition, handler: generateFormulaHandler },
  { definition: diagnoseFormulaDefinition, handler: diagnoseFormulaHandler },
  { definition: evaluateFormulaDefinition, handler: evaluateFormulaHandler },
  { definition: setPrintAreaDefinition, handler: setPrintAreaHandler },
  { definition: zoomDefinition, handler: zoomHandler },
];

export default formulaTools;
