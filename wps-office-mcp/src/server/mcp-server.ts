/**
 * Input: MCP protocol requests
 * Output: Tool call responses
 * Pos: MCP Server core implementation. If you change this file, update this header and the README in its folder.
 * MCP Server implementation of the MCP protocol
 * The core of the system, handles MCP protocol communication
 * Uses the stdio transport, like Claude Desktop
 */

import { Server } from '@modelcontextprotocol/sdk/server/index.js';
import { StdioServerTransport } from '@modelcontextprotocol/sdk/server/stdio.js';
import {
  CallToolRequestSchema,
  ListToolsRequestSchema,
  ErrorCode as McpErrorCode,
  McpError as SdkMcpError,
} from '@modelcontextprotocol/sdk/types.js';

import { toolRegistry, ToolRegistry } from './tool-registry';
import { wpsClient } from '../client/wps-client';
import { ToolCallResult, ToolCategory } from '../types/tools';
import { allTools } from '../tools';
import { createChildLogger } from '../utils/logger';
import { McpError } from '../utils/error';

const logger = createChildLogger('McpServer');

/**
 * MCP Server configuration
 */
export interface McpServerConfig {
  /** Server name */
  name: string;
  /** Server version */
  version: string;
  /** Whether debug mode is on */
  debug?: boolean;
}

/**
 * Default settings
 */
const DEFAULT_CONFIG: McpServerConfig = {
  name: 'wps-office-mcp',
  version: '1.0.0',
  debug: false,
};

/**
 * WPS MCP Server - core server class
 */
export class WpsMcpServer {
  private readonly config: McpServerConfig;
  private readonly server: Server;
  private readonly registry: ToolRegistry;
  private isRunning: boolean = false;

  // Cross-app data cache - needed because WPS on macOS cannot work across apps
  private static dataCache: Map<string, { data: unknown; timestamp: number; appType: string }> = new Map();

  constructor(config?: Partial<McpServerConfig>) {
    this.config = { ...DEFAULT_CONFIG, ...config };
    this.registry = toolRegistry;

    // Create the MCP Server
    this.server = new Server(
      {
        name: this.config.name,
        version: this.config.version,
      },
      {
        capabilities: {
          tools: {},
        },
      }
    );

    // Register the request handlers
    this.setupRequestHandlers();

    // Error handling
    this.server.onerror = (error) => {
      logger.error('MCP Server error', error);
    };

    logger.info('MCP Server created', {
      name: this.config.name,
      version: this.config.version,
    });
  }

  /**
   * Set up the request handlers
   */
  private setupRequestHandlers(): void {
    // Handle tools/list requests
    this.server.setRequestHandler(ListToolsRequestSchema, async () => {
      logger.debug('Handling tools/list request');

      const { tools } = this.registry.listTools();

      logger.info(`Returning ${tools.length} tools`);

      return {
        tools: tools.map((tool) => ({
          name: tool.name,
          description: tool.description,
          inputSchema: tool.inputSchema,
        })),
      };
    });

    // Handle tools/call requests
    this.server.setRequestHandler(CallToolRequestSchema, async (request) => {
      const { name, arguments: args } = request.params;

      logger.debug('Handling tools/call request', { name, args });

      // Check that the tool exists
      if (!this.registry.hasTool(name)) {
        throw new SdkMcpError(
          McpErrorCode.MethodNotFound,
          `Unknown tool: ${name}`
        );
      }

      try {
        // Create the call request and run it
        const callRequest = ToolRegistry.createRequest(name, args || {});
        const result: ToolCallResult = await this.registry.callTool(callRequest);

        return {
          content: result.content,
          isError: !result.success,
        };
      } catch (error) {
        logger.error('Tool call failed', error);

        if (error instanceof McpError) {
          return {
            content: [{ type: 'text', text: error.message }],
            isError: true,
          };
        }

        throw new SdkMcpError(
          McpErrorCode.InternalError,
          error instanceof Error ? error.message : 'Unknown error'
        );
      }
    });
  }

  /**
   * Register the built-in tools - basic WPS operations: Tool
   */
  registerBuiltinTools(): void {
    logger.info('Registering built-in tools');

    // Connection status check Tool
    this.registry.register(
      {
        name: 'wps_check_connection',
        description: 'Check the WPS Office connection status',
        inputSchema: {
          type: 'object',
          properties: {},
        },
        category: ToolCategory.COMMON,
      },
      async () => {
        const connected = await wpsClient.checkConnection();
        const status = wpsClient.getStatus();

        return {
          id: '',
          success: true,
          content: [
            {
              type: 'text',
              text: JSON.stringify({
                connected,
                status,
              }),
            },
          ],
        };
      }
    );

    // Get the current document
    this.registry.register(
      {
        name: 'wps_get_active_document',
        description: 'Get information about the open WPS Writer document',
        inputSchema: {
          type: 'object',
          properties: {},
        },
        category: ToolCategory.DOCUMENT,
      },
      async () => {
        const doc = await wpsClient.getActiveDocument();

        return {
          id: '',
          success: doc !== null,
          content: [
            {
              type: 'text',
              text: doc
                ? JSON.stringify(doc)
                : 'No document is open',
            },
          ],
        };
      }
    );

    // Insert text in the document
    this.registry.register(
      {
        name: 'wps_insert_text',
        description: 'Insert text in the current document',
        inputSchema: {
          type: 'object',
          properties: {
            text: {
              type: 'string',
              description: 'Text to insert',
            },
            position: {
              type: 'number',
              description: 'Insert position (optional, defaults to the cursor)',
            },
          },
          required: ['text'],
        },
        category: ToolCategory.DOCUMENT,
      },
      async (args) => {
        const text = args.text as string;
        const position = args.position as number | undefined;

        const success = await wpsClient.insertText(text, position);

        return {
          id: '',
          success,
          content: [
            {
              type: 'text',
              text: success ? 'Text inserted' : 'Failed to insert text',
            },
          ],
        };
      }
    );

    // Get the current workbook
    this.registry.register(
      {
        name: 'wps_get_active_workbook',
        description: 'Get information about the open WPS Spreadsheets workbook',
        inputSchema: {
          type: 'object',
          properties: {},
        },
        category: ToolCategory.SPREADSHEET,
      },
      async () => {
        const workbook = await wpsClient.getActiveWorkbook();

        return {
          id: '',
          success: workbook !== null,
          content: [
            {
              type: 'text',
              text: workbook
                ? JSON.stringify(workbook)
                : 'No workbook is open',
            },
          ],
        };
      }
    );

    // Read a cell value
    this.registry.register(
      {
        name: 'wps_get_cell_value',
        description: 'Read the value of a cell',
        inputSchema: {
          type: 'object',
          properties: {
            sheet: {
              type: 'string',
              description: 'Worksheet name or index',
            },
            row: {
              type: 'number',
              description: 'Row number (starting from 1)',
            },
            col: {
              type: 'number',
              description: 'Column number (starting from 1)',
            },
          },
          required: ['sheet', 'row', 'col'],
        },
        category: ToolCategory.SPREADSHEET,
      },
      async (args) => {
        const sheet = args.sheet as string | number;
        const row = args.row as number;
        const col = args.col as number;

        const value = await wpsClient.getCellValue(sheet, row, col);

        return {
          id: '',
          success: true,
          content: [
            {
              type: 'text',
              text: JSON.stringify({ value }),
            },
          ],
        };
      }
    );

    // Set a cell value
    this.registry.register(
      {
        name: 'wps_set_cell_value',
        description: 'Set the value of a cell',
        inputSchema: {
          type: 'object',
          properties: {
            sheet: {
              type: 'string',
              description: 'Worksheet name or index',
            },
            row: {
              type: 'number',
              description: 'Row number (starting from 1)',
            },
            col: {
              type: 'number',
              description: 'Column number (starting from 1)',
            },
            value: {
              type: 'string',
              description: 'Value to set',
            },
          },
          required: ['sheet', 'row', 'col', 'value'],
        },
        category: ToolCategory.SPREADSHEET,
      },
      async (args) => {
        const sheet = args.sheet as string | number;
        const row = args.row as number;
        const col = args.col as number;
        const value = args.value;

        const success = await wpsClient.setCellValue(sheet, row, col, value);

        return {
          id: '',
          success,
          content: [
            {
              type: 'text',
              text: success ? 'Cell value set' : 'Failed to set the cell value',
            },
          ],
        };
      }
    );

    // Get the current presentation
    this.registry.register(
      {
        name: 'wps_get_active_presentation',
        description: 'Get information about the open WPS presentation',
        inputSchema: {
          type: 'object',
          properties: {},
        },
        category: ToolCategory.PRESENTATION,
      },
      async () => {
        const presentation = await wpsClient.getActivePresentation();

        return {
          id: '',
          success: presentation !== null,
          content: [
            {
              type: 'text',
              text: presentation
                ? JSON.stringify(presentation)
                : 'No presentation is open',
            },
          ],
        };
      }
    );

    // Run a custom WPS method
    this.registry.register(
      {
        name: 'wps_execute_method',
        description: 'Run a custom WPS API method',
        inputSchema: {
          type: 'object',
          properties: {
            method: {
              type: 'string',
              description: 'API method name',
            },
            params: {
              type: 'object',
              description: 'Method parameters',
            },
            appType: {
              type: 'string',
              description: 'App type: wps (Writer), et (Spreadsheets), wpp (Presentation)',
              enum: ['wps', 'et', 'wpp'],
            },
          },
          required: ['method'],
        },
        category: ToolCategory.COMMON,
      },
      async (args) => {
        const method = args.method as string;
        const params = args.params as Record<string, unknown> | undefined;
        const appType = args.appType as string | undefined;

        const response = await wpsClient.executeMethod(
          method,
          params,
          appType as any
        );

        return {
          id: '',
          success: response.success,
          content: [
            {
              type: 'text',
              text: JSON.stringify(response),
            },
          ],
        };
      }
    );

    // ==================== Cross-app data cache tools ====================
    // Needed because the WPS add-in on macOS cannot work across apps
    // Excel read data → cache in the MCP Server → PPT gets the cache → create a presentation

    // Cache data
    this.registry.register(
      {
        name: 'wps_cache_data',
        description: 'Cache data in the MCP Server to pass it between apps. For example, read data from Excel, cache it, then use it in PPT.',
        inputSchema: {
          type: 'object',
          properties: {
            key: {
              type: 'string',
              description: 'Cache key, used to fetch the data later',
            },
            data: {
              type: 'object',
              description: 'Data to cache (any JSON object)',
            },
            appType: {
              type: 'string',
              description: 'Source app type: et (Spreadsheets), wps (Writer), wpp (Presentation)',
              enum: ['et', 'wps', 'wpp'],
            },
          },
          required: ['key', 'data'],
        },
        category: ToolCategory.COMMON,
      },
      async (args) => {
        const key = args.key as string;
        const data = args.data;
        const appType = (args.appType as string) || 'unknown';

        WpsMcpServer.dataCache.set(key, {
          data,
          timestamp: Date.now(),
          appType,
        });

        logger.info(`Data cached: key=${key}, appType=${appType}`);

        return {
          id: '',
          success: true,
          content: [
            {
              type: 'text',
              text: JSON.stringify({
                success: true,
                key,
                message: ` Data cached. Other apps can fetch it with wps_get_cached_data `,
                cacheSize: WpsMcpServer.dataCache.size,
              }),
            },
          ],
        };
      }
    );

    // Get cached data
    this.registry.register(
      {
        name: 'wps_get_cached_data',
        description: 'Get cached data from the MCP Server, used to pass data between apps.',
        inputSchema: {
          type: 'object',
          properties: {
            key: {
              type: 'string',
              description: 'Cache key',
            },
          },
          required: ['key'],
        },
        category: ToolCategory.COMMON,
      },
      async (args) => {
        const key = args.key as string;
        const cached = WpsMcpServer.dataCache.get(key);

        if (!cached) {
          return {
            id: '',
            success: false,
            content: [
              {
                type: 'text',
                text: JSON.stringify({
                  success: false,
                  error: ` Cache key "${key}" does not exist `,
                  availableKeys: Array.from(WpsMcpServer.dataCache.keys()),
                }),
              },
            ],
          };
        }

        logger.info(`Cache hit: key=${key}, age=${Date.now() - cached.timestamp}ms`);

        return {
          id: '',
          success: true,
          content: [
            {
              type: 'text',
              text: JSON.stringify({
                success: true,
                key,
                data: cached.data,
                appType: cached.appType,
                cachedAt: new Date(cached.timestamp).toISOString(),
              }),
            },
          ],
        };
      }
    );

    // List all caches
    this.registry.register(
      {
        name: 'wps_list_cache',
        description: 'List all cached data keys in the MCP Server',
        inputSchema: {
          type: 'object',
          properties: {},
        },
        category: ToolCategory.COMMON,
      },
      async () => {
        const cacheList = Array.from(WpsMcpServer.dataCache.entries()).map(([key, value]) => ({
          key,
          appType: value.appType,
          cachedAt: new Date(value.timestamp).toISOString(),
          ageMs: Date.now() - value.timestamp,
        }));

        return {
          id: '',
          success: true,
          content: [
            {
              type: 'text',
              text: JSON.stringify({
                success: true,
                count: cacheList.length,
                caches: cacheList,
              }),
            },
          ],
        };
      }
    );

    // Clear the cache
    this.registry.register(
      {
        name: 'wps_clear_cache',
        description: 'Clear cached data in the MCP Server',
        inputSchema: {
          type: 'object',
          properties: {
            key: {
              type: 'string',
              description: 'Cache key to clear. Leave out to clear everything',
            },
          },
        },
        category: ToolCategory.COMMON,
      },
      async (args) => {
        const key = args.key as string | undefined;

        if (key) {
          const deleted = WpsMcpServer.dataCache.delete(key);
          logger.info(`Cache cleared: key=${key}, deleted=${deleted}`);

          return {
            id: '',
            success: true,
            content: [
              {
                type: 'text',
                text: JSON.stringify({
                  success: true,
                  message: deleted ? ` Cache "${key}" cleared` : `Cache "${key}" does not exist `,
                }),
              },
            ],
          };
        } else {
          const count = WpsMcpServer.dataCache.size;
          WpsMcpServer.dataCache.clear();
          logger.info(`All cache cleared: count=${count}`);

          return {
            id: '',
            success: true,
            content: [
              {
                type: 'text',
                text: JSON.stringify({
                  success: true,
                  message: ` All caches cleared, ${count} in total `,
                }),
              },
            ],
          };
        }
      }
    );

    logger.info(`Registered ${this.registry.size} built-in tools`);
  }

  /**
   * Start the server
   */
  async start(): Promise<void> {
    if (this.isRunning) {
      logger.warn('Server is already running');
      return;
    }

    logger.info('Starting MCP Server...');

    // Register the built-in Tools
    this.registerBuiltinTools();

    // Register the Excel, Word and PPT tools - the core features
    this.registry.registerAll(allTools);
    logger.info(`Registered ${allTools.length} professional tools (Excel/Word/PPT)`);

    // Create the stdio transport
    const transport = new StdioServerTransport();

    // Connect the transport
    await this.server.connect(transport);

    this.isRunning = true;
    logger.info('MCP Server started successfully');
  }

  /**
   * Stop the server
   */
  async stop(): Promise<void> {
    if (!this.isRunning) {
      logger.warn('Server is not running');
      return;
    }

    logger.info('Stopping MCP Server...');

    await this.server.close();

    this.isRunning = false;
    logger.info('MCP Server stopped');
  }

  /**
   * Get the server status
   */
  getStatus(): { running: boolean; toolCount: number } {
    return {
      running: this.isRunning,
      toolCount: this.registry.size,
    };
  }
}

// Export a factory function for the singleton
export const createMcpServer = (
  config?: Partial<McpServerConfig>
): WpsMcpServer => {
  return new WpsMcpServer(config);
};

export default WpsMcpServer;
