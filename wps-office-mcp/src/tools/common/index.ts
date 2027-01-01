/**
 * Input: general tool definitions
 * Output: general tool registration array
 * Pos: Common Tools entry point. If you change this file, update this header and the README in its folder.
 * Common Tools entry point - general tools
 * Combines the cross-app Tools
 *
 * Exports all general tools, usable in Word, Excel and PPT
 * Mainly document conversion and other cross-app functions
 */

import { RegisteredTool } from '../../types/tools';
import { convertTools } from './convert';
import { generalTools } from './general';

/**
 * All general Tools
 * Contains:
 * - Conversion Tools: convert_to_pdf, convert_format
 * - General Tools: save, save_as, ping, wire_check, get_app_info, get_selected_text, set_selected_text
 *
 * More general functions can be added later, such as:
 * - Document comparison
 * - Batch processing
 * - Cloud sync
 */
export const commonTools: RegisteredTool[] = [
  ...convertTools,
  ...generalTools,
];

// Separate exports for selective use
export { convertTools } from './convert';
export { generalTools } from './general';

// Separate definitions and handlers, for testing
export {
  convertToPdfDefinition,
  convertToPdfHandler,
  convertFormatDefinition,
  convertFormatHandler,
  getAppTypeByExtension,
  getFormatCode,
} from './convert';

// Definitions and handlers of the general operation tools
export {
  saveDefinition,
  saveHandler,
  saveAsDefinition,
  saveAsHandler,
  pingDefinition,
  pingHandler,
  wireCheckDefinition,
  wireCheckHandler,
  getAppInfoDefinition,
  getAppInfoHandler,
  getSelectedTextDefinition,
  getSelectedTextHandler,
  setSelectedTextDefinition,
  setSelectedTextHandler,
} from './general';

export default commonTools;
