/**
 * Input: conversion tool parameters
 * Output: document conversion result
 * Pos: general document conversion tools. If you change this file, update this header and the README in its folder.
 * Document conversion tools - cross-app formats
 * Converts Word, Excel and PPT documents
 *
 * Contains:
 * - wps_convert_to_pdf: convert to PDF
 * - wps_convert_format: convert between formats (docx<->doc, xlsx<->xls, pptx<->ppt and more)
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
 * Work out which WPS app to use from the file extension
 */
const getAppTypeByExtension = (filePath: string): WpsAppType | null => {
  const ext = filePath.toLowerCase().split('.').pop();

  // Word documents
  if (['doc', 'docx', 'docm', 'dot', 'dotx', 'dotm', 'rtf', 'wps', 'wpt'].includes(ext || '')) {
    return WpsAppType.WRITER;
  }

  // Excel Tables
  if (['xls', 'xlsx', 'xlsm', 'xlsb', 'xlt', 'xltx', 'xltm', 'csv', 'et', 'ett'].includes(ext || '')) {
    return WpsAppType.SPREADSHEET;
  }

  // PPT presentations
  if (['ppt', 'pptx', 'pptm', 'pot', 'potx', 'potm', 'pps', 'ppsx', 'ppsm', 'dps', 'dpt'].includes(ext || '')) {
    return WpsAppType.PRESENTATION;
  }

  return null;
};

/**
 * Get the format code for an output format
 * WPS format codes are mostly compatible with Microsoft Office, with some of its own
 */
const getFormatCode = (format: string, appType: WpsAppType): number => {
  const formatLower = format.toLowerCase();

  switch (appType) {
    case WpsAppType.WRITER:
      // Word document format codes
      // wdFormatDocument = 0 (.doc)
      // wdFormatDocumentDefault = 16 (.docx)
      // wdFormatPDF = 17
      // wdFormatRTF = 6
      // wdFormatXPS = 18
      // wdFormatHTML = 8
      const wordFormats: Record<string, number> = {
        'doc': 0,
        'docx': 16,
        'pdf': 17,
        'rtf': 6,
        'xps': 18,
        'html': 8,
        'htm': 8,
        'txt': 2,  // wdFormatText
        'xml': 11, // wdFormatXML
      };
      return wordFormats[formatLower] ?? 16; // default docx

    case WpsAppType.SPREADSHEET:
      // Excel workbook format codes
      // xlWorkbookNormal = -4143 (.xls)
      // xlOpenXMLWorkbook = 51 (.xlsx)
      // xlTypePDF = 0 (used for PDF export)
      // xlCSV = 6
      // xlHtml = 44
      const excelFormats: Record<string, number> = {
        'xls': -4143,
        'xlsx': 51,
        'xlsm': 52,
        'xlsb': 50,
        'csv': 6,
        'html': 44,
        'htm': 44,
        'pdf': 0, // handled separately
        'xps': 1, // handled separately
      };
      return excelFormats[formatLower] ?? 51; // default xlsx

    case WpsAppType.PRESENTATION:
      // PPT presentation format codes
      // ppSaveAsPresentation = 1 (.ppt)
      // ppSaveAsOpenXMLPresentation = 24 (.pptx)
      // ppSaveAsPDF = 32
      // ppSaveAsHTML = 12
      const pptFormats: Record<string, number> = {
        'ppt': 1,
        'pptx': 24,
        'pptm': 25,
        'pdf': 32,
        'xps': 33,
        'html': 12,
        'htm': 12,
        'png': 18,
        'jpg': 17,
        'jpeg': 17,
        'gif': 16,
        'bmp': 19,
      };
      return pptFormats[formatLower] ?? 24; // default pptx

    default:
      return -1;
  }
};

/**
 * convert to PDF
 * Converts Word, Excel and PPT documents to PDF
 */
export const convertToPdfDefinition: ToolDefinition = {
  name: 'wps_convert_to_pdf',
  description: ` Convert the current document to PDF. Supports Word, Excel and PPT.

Use for:
- "Convert this Word file to PDF"
- "Export a PDF for the client"
- "Save the spreadsheet as PDF"
- "PPT to PDF for printing"

Features:
- Detects the type of the open document automatically
- Output path can be given, otherwise uses the original file name with .pdf
- Keeps the original format and layout `,
  category: ToolCategory.COMMON,
  inputSchema: {
    type: 'object',
    properties: {
      outputPath: {
        type: 'string',
        description: 'PDF output path (including file name). Defaults to the original path with the extension changed to .pdf',
      },
      openAfterExport: {
        type: 'boolean',
        description: 'Whether to open the PDF after export, default false',
      },
    },
    required: [],
  },
};

export const convertToPdfHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { outputPath, openAfterExport } = args as {
    outputPath?: string;
    openAfterExport?: boolean;
  };

  try {
    // Call the WPS add-in to convert
    const response = await wpsClient.executeMethod<{
      success: boolean;
      message: string;
      sourcePath: string;
      outputPath: string;
      appType: string;
      pageCount?: number;
    }>(
      'convertToPDF',
      {
        outputPath: outputPath || '',
        // Cross-platform parameters: send both path and filePath, so the path is not lost when only one name is read
        path: outputPath || '',
        filePath: outputPath || '',
        openAfterExport: openAfterExport || false,
      }
      // appType is not set, so the WPS add-in detects the active app
    );

    if (response.success && response.data) {
      const result = response.data;

      return {
        id: uuidv4(),
        success: true,
        content: [
          {
            type: 'text',
            text: `PDF exported!
Source file: ${result.sourcePath}
Output path: ${result.outputPath}
Document type: ${result.appType}${result.pageCount ? `\nPages: ${result.pageCount}` : ''}`,
          },
        ],
      };
    } else {
      return {
        id: uuidv4(),
        success: false,
        content: [{ type: 'text', text: `PDF export failed: ${response.error}` }],
        error: response.error,
      };
    }
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: `PDF export error: ${errMsg}` }],
      error: errMsg,
    };
  }
};

/**
 * Convert between formats
 * Supports docx<->doc, xlsx<->xls, pptx<->ppt and other conversions
 */
export const convertFormatDefinition: ToolDefinition = {
  name: 'wps_convert_format',
  description: ` Convert the current document to another format.

Use for:
- "Convert docx to doc"
- "Save in the old Excel format for a legacy system"
- "Convert this PPT to pptx"
- "Export as RTF"
- "Convert to an HTML web page"

Supported formats:
- Word: doc, docx, rtf, txt, html, xml
- Excel: xls, xlsx, xlsm, xlsb, csv, html
- PPT: ppt, pptx, pptm, html, png, jpg, gif, bmp

Notes:
- The original document is kept, and the result is saved as a new file
- Some conversions may lose effects (such as newer features that doc does not support) `,
  category: ToolCategory.COMMON,
  inputSchema: {
    type: 'object',
    properties: {
      targetFormat: {
        type: 'string',
        description: 'Target file extension, such as doc, xlsx, ppt, rtf, csv, html',
      },
      outputPath: {
        type: 'string',
        description: 'Output path (including file name). Defaults to the original name with the new extension',
      },
    },
    required: ['targetFormat'],
  },
};

export const convertFormatHandler: ToolHandler = async (
  args: Record<string, unknown>
): Promise<ToolCallResult> => {
  const { targetFormat, outputPath } = args as {
    targetFormat: string;
    outputPath?: string;
  };

  if (!targetFormat || targetFormat.trim() === '') {
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: 'The target format cannot be empty. Specify one, such as doc, xlsx or pdf' }],
      error: 'Target format is empty',
    };
  }

  try {
    // Call the WPS add-in to convert the format
    const response = await wpsClient.executeMethod<{
      success: boolean;
      message: string;
      sourcePath: string;
      sourceFormat: string;
      targetFormat: string;
      outputPath: string;
      appType: string;
    }>(
      'convertFormat',
      {
        targetFormat: targetFormat.toLowerCase().replace(/^\./, ''), // remove the leading dot
        outputPath: outputPath || '',
        // Cross-platform parameters: send both path and filePath, so the path is not lost when only one name is read
        path: outputPath || '',
        filePath: outputPath || '',
      }
      // appType is not set, so the WPS add-in detects it
    );

    if (response.success && response.data) {
      const result = response.data;

      return {
        id: uuidv4(),
        success: true,
        content: [
          {
            type: 'text',
            text: ` Format converted!
Source file: ${result.sourcePath}
Source format: ${result.sourceFormat}
Target format: ${result.targetFormat}
Output path: ${result.outputPath}`,
          },
        ],
      };
    } else {
      return {
        id: uuidv4(),
        success: false,
        content: [{ type: 'text', text: ` Format conversion failed: ${response.error}` }],
        error: response.error,
      };
    }
  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      id: uuidv4(),
      success: false,
      content: [{ type: 'text', text: ` Format conversion error: ${errMsg}` }],
      error: errMsg,
    };
  }
};

/**
 * Export all conversion Tools
 */
export const convertTools: RegisteredTool[] = [
  { definition: convertToPdfDefinition, handler: convertToPdfHandler },
  { definition: convertFormatDefinition, handler: convertFormatHandler },
];

// Export helpers for other modules
export { getAppTypeByExtension, getFormatCode };

export default convertTools;
