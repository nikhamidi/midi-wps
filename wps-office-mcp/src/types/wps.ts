/**
 * Input: WPS communication type definitions
 * Output: WPS types and enums
 * Pos: WPS client type definitions. If you change this file, update this header and the README in its folder.
 * WPS type definitions - client types
 * Types used to communicate with the WPS add-in
 */

/**
 * WPS app types
 */
export enum WpsAppType {
  /** WPS Writer - equivalent to Word */
  WRITER = 'wps',
  /** WPS Spreadsheets - equivalent to Excel */
  SPREADSHEET = 'et',
  /** WPS Presentation - equivalent to PPT */
  PRESENTATION = 'wpp',
}

/**
 * WPS add-in API endpoint settings
 */
export interface WpsEndpointConfig {
  /** Base URL, default localhost:23333 */
  baseUrl: string;
  /** Timeout (milliseconds) */
  timeout: number;
}

/**
 * WPS API call request
 */
export interface WpsApiRequest {
  /** Method name */
  method: string;
  /** Method parameters */
  params?: Record<string, unknown>;
  /** Target app type */
  appType?: WpsAppType;
}

/**
 * WPS API call responses
 */
export interface WpsApiResponse<T = unknown> {
  /** Whether it succeeded */
  success: boolean;
  /** Returned data */
  data?: T;
  /** Error message */
  error?: string;
  /** Error code */
  errorCode?: number;
}

/**
 * Document information
 */
export interface DocumentInfo {
  /** Document name */
  name: string;
  /** Document path */
  path: string;
  /** Whether saved */
  saved: boolean;
  /** Whether read-only */
  readOnly: boolean;
}

/**
 * Workbook information
 */
export interface WorkbookInfo {
  /** Workbook name */
  name: string;
  /** Workbook path */
  path: string;
  /** Worksheets */
  sheets: SheetInfo[];
  /** Index of the active worksheet */
  activeSheetIndex: number;
}

/**
 * Worksheet information
 */
export interface SheetInfo {
  /** Worksheet name */
  name: string;
  /** Worksheet index */
  index: number;
  /** Whether visible */
  visible: boolean;
}

/**
 * Cell range
 */
export interface CellRange {
  /** Start row (from 1) */
  startRow: number;
  /** Start column (from 1) */
  startCol: number;
  /** End row */
  endRow: number;
  /** End column */
  endCol: number;
}

/**
 * Cell data
 */
export interface CellData {
  /** Row number */
  row: number;
  /** Column number */
  col: number;
  /** Value */
  value: string | number | boolean | null;
  /** Formula (if any) */
  formula?: string;
  /** Formatted text */
  text?: string;
}

/**
 * Presentation information
 */
export interface PresentationInfo {
  /** Presentation name */
  name: string;
  /** Presentation path */
  path: string;
  /** Number of slides */
  slideCount: number;
  /** Current slide index */
  currentSlideIndex: number;
}

/**
 * Slide information
 */
export interface SlideInfo {
  /** Slide index */
  index: number;
  /** Slide layout */
  layout: string;
  /** Whether hidden */
  hidden: boolean;
}

/**
 * Text operation parameters
 */
export interface TextOperationParams {
  /** Text to insert or replace */
  text: string;
  /** Position (optional) */
  position?: number;
  /** Whether to replace the selection */
  replaceSelection?: boolean;
}

/**
 * formatting parameters
 */
export interface FormatParams {
  /** Font name */
  fontName?: string;
  /** font size */
  fontSize?: number;
  /** Whether bold */
  bold?: boolean;
  /** Whether italic */
  italic?: boolean;
  /** Whether underlined */
  underline?: boolean;
  /** Font colour (RGB) */
  color?: string;
  /** Background colour (RGB) */
  backgroundColor?: string;
}

/**
 * WPS client state
 */
export interface WpsClientStatus {
  /** Whether connected */
  connected: boolean;
  /** Active app */
  activeApp?: WpsAppType;
  /** Time of the last heartbeat */
  lastHeartbeat?: Date;
  /** Error message */
  error?: string;
}
