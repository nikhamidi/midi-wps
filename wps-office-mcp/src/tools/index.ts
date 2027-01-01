/**
 * Input: Tool definitions
 * Output: Tool registration array
 * Pos: MCP Tools main entry point. If you change this file, update this header and the README in its folder.
 * Tools main entry point - MCP tool registration
 * Combines all Excel, Word, PPT and common Tools
 *
 * Usage:
 * import { allTools } from './tools';
 * toolRegistry.registerAll(allTools);
 *
 * Or import what you need:
 * import { excelTools, wordTools, pptTools, commonTools } from './tools';
 */

import { RegisteredTool } from '../types/tools';
import { excelTools } from './excel';
import { wordTools } from './word';
import { pptTools } from './ppt';
import { commonTools } from './common';

/**
 * All MCP tools (235 in total, plus 12 built-in tools registered in mcp-server.ts, 247 overall)
 *
 * Excel (82 tools):
 *   Formulas (6): set_formula, generate_formula, diagnose_formula, set_array_formula, recalculate, auto_sum
 *   Data (12): read_range, write_range, clean_data, remove_duplicates, sort_range, find_replace, insert_row, add_comment, protect_sheet, set_conditional_format, hide_column, protect_workbook
 *   Charts (4): create_chart, update_chart, export_chart_as_image, export_range_as_image
 *   Pivot tables (2): create_pivot_table, update_pivot_table
 *   Worksheet (16): create_sheet, delete_sheet, rename_sheet, copy_sheet, get_sheet_list, switch_sheet, move_sheet, get_selection, delete_row, insert_column, delete_column, freeze_panes, auto_fill, set_named_range, set_zoom, save_workbook
 *   Formatting (10): set_cell_format, set_cell_style, set_border, set_number_format, merge_cells, unmerge_cells, set_column_width, set_row_height, auto_fit_column, auto_fit_row
 *   Workbook (10): open_workbook, get_open_workbooks, switch_workbook, close_workbook, create_workbook, get_cell_value, set_cell_value, get_formula, get_cell_info, clear_range
 *   Advanced data (7): auto_filter, copy_range, paste_range, fill_series, transpose, text_to_columns, subtotal
 *
 * Word (32 tools):
 *   Formatting (5): apply_style, set_font, generate_toc, insert_bookmark, set_page_setup
 *   Content (14): insert_text, find_replace, insert_table, set_paragraph, get_active_document, insert_image, insert_page_break, set_font_style, insert_comment, set_text_color, get_paragraphs, find_in_document, smart_fill_field, replace_bookmark_content
 *   Document management (9): get_open_documents, switch_document, open_document, get_document_text, insert_header, insert_footer, generate_doc_toc, insert_section_break, set_line_spacing
 *   Proofreading (4): enable_track_changes, get_track_changes_status, replace_range, proofread_basic
 *
 * PPT (112 tools):
 *   Slides (5): add_slide, beautify, unify_font, set_font_color, align_objects
 *   slides (22): delete_slide, duplicate_slide, move_slide, get_slide_count, get_slide_info, switch_slide, set_slide_layout, get_slide_notes, set_slide_notes, add_shape, set_shape_style, add_textbox, set_slide_title, insert_image, set_shape_text, set_animation, set_background, set_slide_size, set_transition, add_chart, set_shape_fill, add_speaker_notes
 *   Presentation management (8): create_presentation, open_presentation, close_presentation, get_open_presentations, switch_presentation, set_slide_theme, copy_slide, insert_slide_image
 *   Text boxes (7): delete_textbox, get_textboxes, set_textbox_text, set_textbox_style, get_slide_title, set_slide_subtitle, set_slide_content
 *
 * Common (9 tools):
 *   Conversion (2): convert_to_pdf, convert_format
 *   (the other 7 tools are in the common/ modules)
 *
 * Built-in tools (12, registered in mcp-server.ts):
 *   wps_check_connection, wps_get_active_document, wps_insert_text, wps_get_active_workbook,
 *   wps_get_cell_value, wps_set_cell_value, wps_get_active_presentation, wps_execute_method,
 *   wps_cache_data, wps_get_cached_data, wps_list_cache, wps_clear_cache
 */
export const allTools: RegisteredTool[] = [
  ...excelTools,
  ...wordTools,
  ...pptTools,
  ...commonTools,
];

// Separate exports by app
export { excelTools } from './excel';
export { wordTools } from './word';
export { pptTools } from './ppt';
export { commonTools } from './common';

// Excel exports
export {
  formulaTools,
  dataTools,
  setFormulaDefinition,
  setFormulaHandler,
  generateFormulaDefinition,
  generateFormulaHandler,
  diagnoseFormulaDefinition,
  diagnoseFormulaHandler,
  readRangeDefinition,
  readRangeHandler,
  writeRangeDefinition,
  writeRangeHandler,
  cleanDataDefinition,
  cleanDataHandler,
  removeDuplicatesDefinition,
  removeDuplicatesHandler,
} from './excel';

// Word exports
export {
  formatTools,
  contentTools,
  proofreadTools,
  applyStyleDefinition,
  applyStyleHandler,
  setFontDefinition,
  setFontHandler,
  generateTocDefinition,
  generateTocHandler,
  insertTextDefinition,
  insertTextHandler,
  findReplaceDefinition,
  findReplaceHandler,
} from './word';

// PPT exports
export {
  slideTools,
  addSlideDefinition,
  addSlideHandler,
  beautifyDefinition,
  beautifyHandler,
  unifyFontDefinition,
  unifyFontHandler,
} from './ppt';

// Common exports
export {
  convertTools,
  convertToPdfDefinition,
  convertToPdfHandler,
  convertFormatDefinition,
  convertFormatHandler,
  getAppTypeByExtension,
  getFormatCode,
} from './common';

/**
 * Get the total number of tools
 */
export const getToolCount = (): number => allTools.length;

/**
 * Get the number of tools by app
 */
export const getToolCountByApp = (): { excel: number; word: number; ppt: number; common: number } => ({
  excel: excelTools.length,
  word: wordTools.length,
  ppt: pptTools.length,
  common: commonTools.length,
});

export default allTools;
