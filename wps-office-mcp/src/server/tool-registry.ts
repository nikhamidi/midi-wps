/**
 * Input: Tool definitions and call requests
 * Output: Tool results
 * Pos: MCP Tool registration and dispatch centre. If you change this file, update this header and the README in its folder.
 * Tool registration and management
 * Every tool must be registered here: Tool
 * Open for extension, closed for modification
 */

import { v4 as uuidv4 } from 'uuid';
import {
  ToolDefinition,
  ToolHandler,
  RegisteredTool,
  ToolCallRequest,
  ToolCallResult,
  ToolCategory,
  ListToolsResponse,
} from '../types/tools';
import { createChildLogger } from '../utils/logger';
import {
  ToolNotFoundError,
  ToolExecutionError,
  InvalidParamsError,
  McpError,
} from '../utils/error';

const logger = createChildLogger('ToolRegistry');

/**
 * Tool registry - singleton
 */
export class ToolRegistry {
  private static instance: ToolRegistry;
  private readonly tools: Map<string, RegisteredTool>;
  private readonly categories: Map<ToolCategory, Set<string>>;

  private constructor() {
    this.tools = new Map();
    this.categories = new Map();

    // Set up the categories
    Object.values(ToolCategory).forEach((category) => {
      this.categories.set(category, new Set());
    });

    logger.info('ToolRegistry initialized');
  }

  /**
   * Get the singleton
   */
  static getInstance(): ToolRegistry {
    if (!ToolRegistry.instance) {
      ToolRegistry.instance = new ToolRegistry();
    }
    return ToolRegistry.instance;
  }

  /**
   * Register a tool
   * Only registers, nothing else
   */
  register(definition: ToolDefinition, handler: ToolHandler): void {
    const { name, category } = definition;

    // Skip tools that are already registered instead of crashing, so an old build does not stop the server from starting
    if (this.tools.has(name)) {
      logger.warn(`Tool already registered, skipping: ${name}`);
      return;
    }

    // Register the Tool
    this.tools.set(name, { definition, handler });

    // Add to the category
    const toolCategory = category || ToolCategory.COMMON;
    this.categories.get(toolCategory)?.add(name);

    logger.info(`Tool registered: ${name}`, { category: toolCategory });
  }

  /**
   * Register several tools at once
   */
  registerAll(tools: Array<{ definition: ToolDefinition; handler: ToolHandler }>): void {
    tools.forEach(({ definition, handler }) => {
      this.register(definition, handler);
    });
    logger.info(`Batch registered ${tools.length} tools`);
  }

  /**
   * Unregister a tool
   */
  unregister(name: string): boolean {
    const tool = this.tools.get(name);
    if (!tool) {
      return false;
    }

    this.tools.delete(name);

    // Remove from the category
    const category = tool.definition.category || ToolCategory.COMMON;
    this.categories.get(category)?.delete(name);

    logger.info(`Tool unregistered: ${name}`);
    return true;
  }

  /**
   * Get a tool definition
   */
  getTool(name: string): RegisteredTool | undefined {
    return this.tools.get(name);
  }

  /**
   * Check that the tool exists
   */
  hasTool(name: string): boolean {
    return this.tools.has(name);
  }

  /**
   * Get all tool definitions - used by MCP tools/list
   */
  listTools(): ListToolsResponse {
    const tools = Array.from(this.tools.values()).map((t) => t.definition);
    return { tools };
  }

  /**
   * Get by category: Tools
   */
  getToolsByCategory(category: ToolCategory): ToolDefinition[] {
    const toolNames = this.categories.get(category);
    if (!toolNames) {
      return [];
    }

    return Array.from(toolNames)
      .map((name) => this.tools.get(name)?.definition)
      .filter((t): t is ToolDefinition => t !== undefined);
  }

  /**
   * Call a tool - runs its handler
   * Core method that handles tool calls
   */
  async callTool(request: ToolCallRequest): Promise<ToolCallResult> {
    const { id, name, arguments: args } = request;
    const startTime = Date.now();

    logger.debug(`Calling tool: ${name}`, { id, args });

    // Check that the tool exists
    const tool = this.tools.get(name);
    if (!tool) {
      throw new ToolNotFoundError(name);
    }

    try {
      // Validate the arguments
      this.validateArguments(tool.definition, args);

      // Run handler
      const result = await tool.handler(args);

      const duration = Date.now() - startTime;
      logger.info(`Tool executed: ${name}`, { id, duration, success: result.success });

      return {
        ...result,
        id,
      };
    } catch (error) {
      const duration = Date.now() - startTime;

      if (error instanceof McpError) {
        logger.error(`Tool execution failed: ${name}`, error, { id, duration });
        return {
          id,
          success: false,
          content: [{ type: 'text', text: error.message }],
          error: error.message,
        };
      }

      const execError = new ToolExecutionError(
        name,
        error instanceof Error ? error : new Error(String(error))
      );

      logger.error(`Tool execution failed: ${name}`, execError, { id, duration });

      return {
        id,
        success: false,
        content: [{ type: 'text', text: execError.message }],
        error: execError.message,
      };
    }
  }

  /**
   * Validate the arguments - check that all required ones are present
   */
  private validateArguments(
    definition: ToolDefinition,
    args: Record<string, unknown>
  ): void {
    const { inputSchema } = definition;
    const required = inputSchema.required || [];

    for (const param of required) {
      if (!(param in args) || args[param] === undefined || args[param] === null) {
        throw new InvalidParamsError(`Missing required parameter: ${param}`, {
          toolName: definition.name,
          missingParam: param,
        });
      }
    }

    // TODO: stricter type checks could be added
  }

  /**
   * Get the number of tools
   */
  get size(): number {
    return this.tools.size;
  }

  /**
   * Remove all tools - for tests only
   */
  clear(): void {
    this.tools.clear();
    this.categories.forEach((set) => set.clear());
    logger.warn('All tools cleared');
  }

  /**
   * Create a tool call request - helper
   */
  static createRequest(
    name: string,
    args: Record<string, unknown>
  ): ToolCallRequest {
    return {
      id: uuidv4(),
      name,
      arguments: args,
    };
  }
}

// Export a singleton
export const toolRegistry = ToolRegistry.getInstance();

/**
 * Decorator that registers a Tool
 * Usage: @RegisterTool(definition)
 */
export function RegisterTool(definition: ToolDefinition) {
  return function (
    _target: unknown,
    _propertyKey: string,
    descriptor: PropertyDescriptor
  ): PropertyDescriptor {
    const originalMethod = descriptor.value as ToolHandler;
    toolRegistry.register(definition, originalMethod);
    return descriptor;
  };
}

/**
 * Shortcut registration function
 */
export const registerTool = (
  definition: ToolDefinition,
  handler: ToolHandler
): void => {
  toolRegistry.register(definition, handler);
};

export default ToolRegistry;
