/**
 * Input: Word tool definitions
 * Output: Word tool registration array
 * Pos: Word Tools entry point. If you change this file, update this header and the README in its folder.
 * Word Tools entry point - Word tools
 * Combines all formatting, content, document and proofreading Tools
 */

import { RegisteredTool } from '../../types/tools';
import { formatTools } from './format';
import { contentTools } from './content';
import { documentTools } from './document';
import { proofreadTools } from './proofread';

/**
 * All Word Tools
 * Contains:
 * - Formatting Tools: apply_style, set_font, generate_toc, insert_bookmark, set_page_setup
 * - Content Tools: insert_text, find_replace, insert_table, set_paragraph, get_active_document, insert_image, set_font_style
 * - Document management Tools: get_open_documents, switch_document, open_document, get_document_text, insert_header, insert_footer, generate_doc_toc
 * - Proofreading Tools: enable_track_changes, get_track_changes_status, replace_range, proofread_basic
 */
export const wordTools: RegisteredTool[] = [
  ...formatTools,
  ...contentTools,
  ...documentTools,
  ...proofreadTools,
];

// Separate exports for selective use
export { formatTools } from './format';
export { contentTools } from './content';
export { documentTools } from './document';
export { proofreadTools } from './proofread';

// Separate definitions and handlers, for testing
export {
  applyStyleDefinition,
  applyStyleHandler,
  setFontDefinition,
  setFontHandler,
  generateTocDefinition,
  generateTocHandler,
  insertBookmarkDefinition,
  insertBookmarkHandler,
  setPageSetupDefinition,
  setPageSetupHandler,
} from './format';

export {
  insertTextDefinition,
  insertTextHandler,
  findReplaceDefinition,
  findReplaceHandler,
  insertTableDefinition,
  insertTableHandler,
  setParagraphDefinition,
  setParagraphHandler,
  getActiveDocumentDefinition,
  getActiveDocumentHandler,
  insertImageDefinition,
  insertImageHandler,
  insertPageBreakDefinition,
  insertPageBreakHandler,
  setFontStyleDefinition,
  setFontStyleHandler,
  insertCommentDefinition,
  insertCommentHandler,
  setTextColorDefinition,
  setTextColorHandler,
  getParagraphsDefinition,
  getParagraphsHandler,
  findInDocumentDefinition,
  findInDocumentHandler,
  smartFillFieldDefinition,
  smartFillFieldHandler,
  replaceBookmarkContentDefinition,
  replaceBookmarkContentHandler,
} from './content';

export {
  getOpenDocumentsDefinition,
  getOpenDocumentsHandler,
  switchDocumentDefinition,
  switchDocumentHandler,
  openDocumentDefinition,
  openDocumentHandler,
  getDocumentTextDefinition,
  getDocumentTextHandler,
  insertHeaderDefinition,
  insertHeaderHandler,
  insertFooterDefinition,
  insertFooterHandler,
  generateDocTocDefinition,
  generateDocTocHandler,
  insertSectionBreakDefinition,
  insertSectionBreakHandler,
  setLineSpacingDefinition,
  setLineSpacingHandler,
} from './document';

export {
  enableTrackChangesDefinition,
  enableTrackChangesHandler,
  getTrackChangesStatusDefinition,
  getTrackChangesStatusHandler,
  replaceRangeDefinition,
  replaceRangeHandler,
  proofreadBasicDefinition,
  proofreadBasicHandler,
} from './proofread';

export default wordTools;
