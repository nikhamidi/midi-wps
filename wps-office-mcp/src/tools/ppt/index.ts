/**
 * Input: PPT tool definitions
 * Output: PPT tool registration array
 * Pos: PPT Tools entry point. If you change this file, update this header and the README in its folder.
 * PPT Tools entry point - PPT tools
 *
 * Combines all PPT Tools
 * Contains:
 * - Slides Tools: add_slide, beautify, unify_font
 * - slides Tools: delete_slide, duplicate_slide, move_slide, get_slide_count,
 *   get_slide_info, switch_slide, set_slide_layout, get_slide_notes, set_slide_notes,
 *   add_shape, set_shape_style, add_textbox, set_slide_title, insert_image, set_shape_text,
 *   set_animation, set_background, set_slide_size
 * - Presentation management Tools: create_presentation, open_presentation, close_presentation, get_open_presentations, switch_presentation, set_slide_theme, copy_slide, insert_slide_image
 * - Background and page information Tools: set_slide_background, set_background_color, set_background_image,
 *   set_slide_number, set_ppt_footer, set_ppt_date_time, duplicate_shape, set_shape_z_order
 * - Shape basics Tools: delete_shape, get_shapes, set_shape_position, set_shape_shadow,
 *   set_shape_gradient, set_shape_border, set_shape_transparency, align_shapes,
 *   distribute_shapes, group_shapes
 * - Images Tools: insert_ppt_image, delete_ppt_image, set_image_style, export_slide_as_image
 * - Animation and transition Tools: add_animation, remove_animation, get_animations, set_animation_order,
 *   add_animation_preset, add_emphasis_animation, set_slide_transition, remove_slide_transition, apply_transition_to_all
 * - Chart and flowchart Tools: insert_ppt_chart, set_ppt_chart_data, set_ppt_chart_style,
 *   create_flow_chart, create_org_chart, create_timeline
 * - Miscellaneous Tools: get_slide_master, set_master_background, add_master_element,
 *   set_3d_rotation, set_3d_depth, set_3d_material, create_3d_text,
 *   add_ppt_hyperlink, remove_ppt_hyperlink, find_ppt_text, replace_ppt_text, start_slide_show
 * - Data visualisation Tools: create_progress_bar, create_gauge, create_mini_charts, create_donut_chart,
 *   auto_layout, smart_distribute, create_grid
 * - Tables Tools: insert_table, set_table_cell, get_table_cell, set_table_style, set_table_cell_style, set_table_row_style
 * - advanced design Tools: apply_color_scheme, auto_beautify_slide, beautify_all_slides, create_kpi_cards, create_styled_table, add_title_decoration, add_page_indicator, set_background_gradient
 */

import { RegisteredTool } from '../../types/tools';
import { slideTools } from './slide';
import { slideOpsTools } from './slide-ops';
import { presentationTools } from './presentation';
import { textboxTools } from './textbox';
import { backgroundTools } from './background';
import { shapeBasicTools } from './shape-basic';
import { imageTools } from './image';
import { animationTools } from './animation';
import { chartFlowTools } from './chart-flow';
import { miscTools } from './misc';
import { dataVizTools } from './data-viz';
import { tableTools } from './table';
import { beautifyAdvancedTools } from './beautify-advanced';

/**
 * All PPT Tools
 * Contains:
 * - Slides Tools: add_slide, beautify, unify_font
 * - slides Tools: delete_slide, duplicate_slide, move_slide, get_slide_count,
 *   get_slide_info, switch_slide, set_slide_layout, get_slide_notes, set_slide_notes
 * - Presentation management Tools: create_presentation, open_presentation, close_presentation, get_open_presentations, switch_presentation
 * - Tables Tools: insert_table, set_table_cell, get_table_cell, set_table_style, set_table_cell_style, set_table_row_style
 * - advanced design Tools: apply_color_scheme, auto_beautify_slide, beautify_all_slides, create_kpi_cards, create_styled_table, add_title_decoration, add_page_indicator, set_background_gradient
 */
export const pptTools: RegisteredTool[] = [
  ...slideTools,
  ...slideOpsTools,
  ...presentationTools,
  ...textboxTools,
  ...backgroundTools,
  ...shapeBasicTools,
  ...imageTools,
  ...animationTools,
  ...chartFlowTools,
  ...miscTools,
  ...dataVizTools,
  ...tableTools,
  ...beautifyAdvancedTools,
];

// Separate exports for selective use
export { slideTools } from './slide';
export { slideOpsTools } from './slide-ops';
export { presentationTools } from './presentation';
export { textboxTools } from './textbox';
export { backgroundTools } from './background';
export { shapeBasicTools } from './shape-basic';
export { imageTools } from './image';
export { animationTools } from './animation';
export { chartFlowTools } from './chart-flow';
export { miscTools } from './misc';
export { dataVizTools } from './data-viz';
export { tableTools } from './table';
export { beautifyAdvancedTools } from './beautify-advanced';

// Separate definitions and handlers, for testing
export {
  addSlideDefinition,
  addSlideHandler,
  beautifyDefinition,
  beautifyHandler,
  unifyFontDefinition,
  unifyFontHandler,
  alignObjectsDefinition,
  alignObjectsHandler,
  setFontColorDefinition,
  setFontColorHandler,
} from './slide';

export {
  deleteSlideDefinition,
  deleteSlideHandler,
  duplicateSlideDefinition,
  duplicateSlideHandler,
  moveSlideDefinition,
  moveSlideHandler,
  getSlideCountDefinition,
  getSlideCountHandler,
  getSlideInfoDefinition,
  getSlideInfoHandler,
  switchSlideDefinition,
  switchSlideHandler,
  setSlideLayoutDefinition,
  setSlideLayoutHandler,
  getSlideNotesDefinition,
  getSlideNotesHandler,
  setSlideNotesDefinition,
  setSlideNotesHandler,
  addShapeDefinition,
  addShapeHandler,
  setShapeStyleDefinition,
  setShapeStyleHandler,
  addTextboxDefinition,
  addTextboxHandler,
  setSlideTitleDefinition,
  setSlideTitleHandler,
  insertImageDefinition,
  insertImageHandler,
  setShapeTextDefinition,
  setShapeTextHandler,
  setAnimationDefinition,
  setAnimationHandler,
  setBackgroundDefinition,
  setBackgroundHandler,
  setSlideSizeDefinition,
  setSlideSizeHandler,
  addChartDefinition,
  addChartHandler,
  addSpeakerNotesDefinition,
  addSpeakerNotesHandler,
  setShapeFillDefinition,
  setShapeFillHandler,
  setTransitionDefinition,
  setTransitionHandler,
} from './slide-ops';

export {
  createPresentationDefinition,
  createPresentationHandler,
  openPresentationDefinition,
  openPresentationHandler,
  closePresentationDefinition,
  closePresentationHandler,
  getOpenPresentationsDefinition,
  getOpenPresentationsHandler,
  switchPresentationDefinition,
  switchPresentationHandler,
  setSlideThemeDefinition,
  setSlideThemeHandler,
  copySlideDefinition,
  copySlideHandler,
  insertSlideImageDefinition,
  insertSlideImageHandler,
  insertSlidesFromFileDefinition,
  insertSlidesFromFileHandler,
  setActiveTargetDefinition,
  setActiveTargetHandler,
} from './presentation';

export {
  deleteTextboxDefinition,
  deleteTextboxHandler,
  getTextboxesDefinition,
  getTextboxesHandler,
  setTextboxTextDefinition,
  setTextboxTextHandler,
  setTextboxStyleDefinition,
  setTextboxStyleHandler,
  getSlideTitleDefinition,
  getSlideTitleHandler,
  setSlideSubtitleDefinition,
  setSlideSubtitleHandler,
  setSlideContentDefinition,
  setSlideContentHandler,
} from './textbox';

export {
  setSlideBackgroundDefinition,
  setSlideBackgroundHandler,
  setBackgroundColorDefinition,
  setBackgroundColorHandler,
  setBackgroundImageDefinition,
  setBackgroundImageHandler,
  setSlideNumberDefinition,
  setSlideNumberHandler,
  setPptFooterDefinition,
  setPptFooterHandler,
  setPptDateTimeDefinition,
  setPptDateTimeHandler,
  duplicateShapeDefinition,
  duplicateShapeHandler,
  setShapeZOrderDefinition,
  setShapeZOrderHandler,
} from './background';

export {
  deleteShapeDefinition,
  deleteShapeHandler,
  getShapesDefinition,
  getShapesHandler,
  setShapePositionDefinition,
  setShapePositionHandler,
  setShapeShadowDefinition,
  setShapeShadowHandler,
  setShapeGradientDefinition,
  setShapeGradientHandler,
  setShapeBorderDefinition,
  setShapeBorderHandler,
  setShapeTransparencyDefinition,
  setShapeTransparencyHandler,
  alignShapesDefinition,
  alignShapesHandler,
  distributeShapesDefinition,
  distributeShapesHandler,
  groupShapesDefinition,
  groupShapesHandler,
} from './shape-basic';

export {
  insertPptImageDefinition,
  insertPptImageHandler,
  deletePptImageDefinition,
  deletePptImageHandler,
  setImageStyleDefinition,
  setImageStyleHandler,
  exportSlideAsImageDefinition,
  exportSlideAsImageHandler,
  replacePptImageDefinition,
  replacePptImageHandler,
} from './image';

export {
  addAnimationDefinition,
  addAnimationHandler,
  removeAnimationDefinition,
  removeAnimationHandler,
  getAnimationsDefinition,
  getAnimationsHandler,
  setAnimationOrderDefinition,
  setAnimationOrderHandler,
  addAnimationPresetDefinition,
  addAnimationPresetHandler,
  addEmphasisAnimationDefinition,
  addEmphasisAnimationHandler,
  setSlideTransitionDefinition,
  setSlideTransitionHandler,
  removeSlideTransitionDefinition,
  removeSlideTransitionHandler,
  applyTransitionToAllDefinition,
  applyTransitionToAllHandler,
} from './animation';

export {
  insertPptChartDefinition,
  insertPptChartHandler,
  setPptChartDataDefinition,
  setPptChartDataHandler,
  setPptChartStyleDefinition,
  setPptChartStyleHandler,
  createFlowChartDefinition,
  createFlowChartHandler,
  createOrgChartDefinition,
  createOrgChartHandler,
  createTimelineDefinition,
  createTimelineHandler,
} from './chart-flow';

export {
  getSlideMasterDefinition,
  getSlideMasterHandler,
  setMasterBackgroundDefinition,
  setMasterBackgroundHandler,
  addMasterElementDefinition,
  addMasterElementHandler,
  set3DRotationDefinition,
  set3DRotationHandler,
  set3DDepthDefinition,
  set3DDepthHandler,
  set3DMaterialDefinition,
  set3DMaterialHandler,
  create3DTextDefinition,
  create3DTextHandler,
  addPptHyperlinkDefinition,
  addPptHyperlinkHandler,
  removePptHyperlinkDefinition,
  removePptHyperlinkHandler,
  findPptTextDefinition,
  findPptTextHandler,
  replacePptTextDefinition,
  replacePptTextHandler,
  startSlideShowDefinition,
  startSlideShowHandler,
} from './misc';

export {
  createProgressBarDefinition,
  createProgressBarHandler,
  createGaugeDefinition,
  createGaugeHandler,
  createMiniChartsDefinition,
  createMiniChartsHandler,
  createDonutChartDefinition,
  createDonutChartHandler,
  autoLayoutDefinition,
  autoLayoutHandler,
  smartDistributeDefinition,
  smartDistributeHandler,
  createGridDefinition,
  createGridHandler,
} from './data-viz';

export {
  insertPptTableDefinition,
  insertPptTableHandler,
  setPptTableCellDefinition,
  setPptTableCellHandler,
  getPptTableCellDefinition,
  getPptTableCellHandler,
  setPptTableStyleDefinition,
  setPptTableStyleHandler,
  setPptTableCellStyleDefinition,
  setPptTableCellStyleHandler,
  setPptTableRowStyleDefinition,
  setPptTableRowStyleHandler,
} from './table';

export {
  applyColorSchemeDefinition,
  applyColorSchemeHandler,
  autoBeautifySlideDefinition,
  autoBeautifySlideHandler,
  beautifyAllSlidesDefinition,
  beautifyAllSlidesHandler,
  createKpiCardsDefinition,
  createKpiCardsHandler,
  createStyledTableDefinition,
  createStyledTableHandler,
  addTitleDecorationDefinition,
  addTitleDecorationHandler,
  addPageIndicatorDefinition,
  addPageIndicatorHandler,
  setBackgroundGradientDefinition,
  setBackgroundGradientHandler,
} from './beautify-advanced';

export default pptTools;
