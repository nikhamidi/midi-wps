/**
 * Input: MCP Tool types and Schema
 * Output: Tool type definitions
 * Pos: MCP Tool type definition module. If you change this file, update this header and the README in its folder.
 * Tool type definitions
 * Defines all types related to MCP tools
 */

/**
 * Tool JSON Schema type of the tool parameters
 */
export interface ToolParameterSchema {
  type: 'string' | 'number' | 'boolean' | 'object' | 'array';
  description?: string;
  enum?: string[];
  items?: ToolParameterSchema;
  properties?: Record<string, ToolParameterSchema>;
  required?: string[];
  default?: unknown;
}

/**
 * Tool input Schema definition
 */
export interface ToolInputSchema {
  type: 'object';
  properties: Record<string, ToolParameterSchema>;
  required?: string[];
}

/**
 * Tool definition - tool structure from the MCP protocol
 */
export interface ToolDefinition {
  /** Tool name, unique identifier */
  name: string;
  /** Tool description, tells the AI what the tool does */
  description: string;
  /** Input parameter Schema */
  inputSchema: ToolInputSchema;
  /** Tool category */
  category?: ToolCategory;
}

/**
 * Tool categories - one for each WPS app
 */
export enum ToolCategory {
  /** Document operations - Word */
  DOCUMENT = 'document',
  /** Spreadsheet operations - Excel */
  SPREADSHEET = 'spreadsheet',
  /** Presentation operations - PPT */
  PRESENTATION = 'presentation',
  /** General operations - cross-app functions */
  COMMON = 'common',
}

/**
 * Tool call request
 */
export interface ToolCallRequest {
  /** Request ID, for tracing */
  id: string;
  /** Tool name */
  name: string;
  /** Call arguments */
  arguments: Record<string, unknown>;
}

/**
 * Tool call result
 */
export interface ToolCallResult {
  /** Matching request ID */
  id: string;
  /** Whether it succeeded */
  success: boolean;
  /** Returned content */
  content: ToolContent[];
  /** Error message (on failure) */
  error?: string;
}

/**
 * Tool returned content type
 */
export interface ToolContent {
  type: 'text' | 'image' | 'resource';
  text?: string;
  data?: string;
  mimeType?: string;
}

/**
 * Tool handler type
 */
export type ToolHandler = (
  args: Record<string, unknown>
) => Promise<ToolCallResult>;

/**
 * Full information of a registered tool
 */
export interface RegisteredTool {
  definition: ToolDefinition;
  handler: ToolHandler;
}

/**
 * Tool list response
 */
export interface ListToolsResponse {
  tools: ToolDefinition[];
}

/**
 * Tool call responses
 */
export interface CallToolResponse {
  content: ToolContent[];
  isError?: boolean;
}
