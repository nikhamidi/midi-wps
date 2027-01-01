/**
 * Input: error messages and codes
 * Output: standard error objects
 * Pos: MCP error handling module. If you change this file, update this header and the README in its folder.
 * Error handling helpers
 * Shared by all modules
 */

import { log } from './logger';

/**
 * Error codes
 */
export enum ErrorCode {
  // General errors 1xxx
  UNKNOWN = 1000,
  INVALID_PARAMS = 1001,
  TIMEOUT = 1002,
  INTERNAL_ERROR = 1003,

  // WPS connection errors 2xxx
  WPS_CONNECTION_FAILED = 2001,
  WPS_NOT_RUNNING = 2002,
  WPS_API_ERROR = 2003,
  WPS_TIMEOUT = 2004,

  // Tool errors 3xxx
  TOOL_NOT_FOUND = 3001,
  TOOL_EXECUTION_FAILED = 3002,
  TOOL_INVALID_ARGS = 3003,
  TOOL_ALREADY_REGISTERED = 3004,

  // MCP protocol errors 4xxx
  MCP_INVALID_REQUEST = 4001,
  MCP_METHOD_NOT_FOUND = 4002,
  MCP_PARSE_ERROR = 4003,
}

/**
 * Base class of all custom errors
 */
export class McpError extends Error {
  public readonly code: ErrorCode;
  public readonly details?: Record<string, unknown>;
  public readonly timestamp: Date;

  constructor(
    message: string,
    code: ErrorCode = ErrorCode.UNKNOWN,
    details?: Record<string, unknown>
  ) {
    super(message);
    this.name = 'McpError';
    this.code = code;
    this.details = details;
    this.timestamp = new Date();

    // Keep the prototype chain correct
    Object.setPrototypeOf(this, McpError.prototype);
  }

  /**
   * Convert to JSON
   */
  toJSON(): Record<string, unknown> {
    return {
      name: this.name,
      message: this.message,
      code: this.code,
      details: this.details,
      timestamp: this.timestamp.toISOString(),
      stack: this.stack,
    };
  }
}

/**
 * WPS connection error
 */
export class WpsConnectionError extends McpError {
  constructor(message: string, details?: Record<string, unknown>) {
    super(message, ErrorCode.WPS_CONNECTION_FAILED, details);
    this.name = 'WpsConnectionError';
    Object.setPrototypeOf(this, WpsConnectionError.prototype);
  }
}

/**
 * WPS API error returned by the WPS API
 */
export class WpsApiError extends McpError {
  constructor(message: string, details?: Record<string, unknown>) {
    super(message, ErrorCode.WPS_API_ERROR, details);
    this.name = 'WpsApiError';
    Object.setPrototypeOf(this, WpsApiError.prototype);
  }
}

/**
 * Tool not found error
 */
export class ToolNotFoundError extends McpError {
  constructor(toolName: string) {
    super(`Tool not found: ${toolName}`, ErrorCode.TOOL_NOT_FOUND, { toolName });
    this.name = 'ToolNotFoundError';
    Object.setPrototypeOf(this, ToolNotFoundError.prototype);
  }
}

/**
 * Tool execution error
 */
export class ToolExecutionError extends McpError {
  constructor(toolName: string, originalError: Error, details?: Record<string, unknown>) {
    super(
      `Tool execution failed: ${toolName} - ${originalError.message}`,
      ErrorCode.TOOL_EXECUTION_FAILED,
      { toolName, originalError: originalError.message, ...details }
    );
    this.name = 'ToolExecutionError';
    Object.setPrototypeOf(this, ToolExecutionError.prototype);
  }
}

/**
 * Argument validation error
 */
export class InvalidParamsError extends McpError {
  constructor(message: string, details?: Record<string, unknown>) {
    super(message, ErrorCode.INVALID_PARAMS, details);
    this.name = 'InvalidParamsError';
    Object.setPrototypeOf(this, InvalidParamsError.prototype);
  }
}

/**
 * Timeout error
 */
export class TimeoutError extends McpError {
  constructor(operation: string, timeoutMs: number) {
    super(
      `Operation timed out: ${operation} (${timeoutMs}ms)`,
      ErrorCode.TIMEOUT,
      { operation, timeoutMs }
    );
    this.name = 'TimeoutError';
    Object.setPrototypeOf(this, TimeoutError.prototype);
  }
}

/**
 * Error helpers
 */
export const errorUtils = {
  /**
   * Wrap any error as McpError
   */
  wrap(error: unknown, defaultMessage = 'An error occurred'): McpError {
    if (error instanceof McpError) {
      return error;
    }

    if (error instanceof Error) {
      return new McpError(error.message, ErrorCode.INTERNAL_ERROR, {
        originalName: error.name,
        stack: error.stack,
      });
    }

    return new McpError(
      typeof error === 'string' ? error : defaultMessage,
      ErrorCode.UNKNOWN,
      { originalError: error }
    );
  },

  /**
   * Log an error and throw it again
   */
  logAndThrow(error: unknown, context?: string): never {
    const mcpError = errorUtils.wrap(error);
    log.error(context ? `${context}: ${mcpError.message}` : mcpError.message, mcpError);
    throw mcpError;
  },

  /**
   * Run safely - returns a default value on error
   */
  async safeExecute<T>(
    fn: () => Promise<T>,
    defaultValue: T,
    context?: string
  ): Promise<T> {
    try {
      return await fn();
    } catch (error) {
      const mcpError = errorUtils.wrap(error);
      log.error(
        context ? `${context}: ${mcpError.message}` : mcpError.message,
        mcpError
      );
      return defaultValue;
    }
  },

  /**
   * Check for a specific error type
   */
  isErrorCode(error: unknown, code: ErrorCode): boolean {
    return error instanceof McpError && error.code === code;
  },
};

/**
 * Format an error message for the user
 */
export const formatErrorForUser = (error: McpError): string => {
  switch (error.code) {
    case ErrorCode.WPS_CONNECTION_FAILED:
    case ErrorCode.WPS_NOT_RUNNING:
      return 'Could not connect to WPS Office. Make sure WPS is running and the add-in is installed';
    case ErrorCode.WPS_TIMEOUT:
    case ErrorCode.TIMEOUT:
      return ` Operation timed out, try again later${error.details?.operation ? ' (' + error.details.operation + ')' : ''}`;
    case ErrorCode.WPS_API_ERROR:
      return `WPS API call failed: ${error.message}`;
    case ErrorCode.TOOL_NOT_FOUND:
      return ` Tool not found: ${error.details?.toolName}`;
    case ErrorCode.TOOL_EXECUTION_FAILED:
      return ` Tool failed${error.details?.toolName ? ' (' + error.details.toolName + ')' : ''}: ${error.message}`;
    case ErrorCode.TOOL_INVALID_ARGS:
    case ErrorCode.INVALID_PARAMS:
      return ` Invalid argument: ${error.message}`;
    case ErrorCode.TOOL_ALREADY_REGISTERED:
      return ` The tool is already registered: ${error.details?.toolName}`;
    case ErrorCode.MCP_INVALID_REQUEST:
      return 'Invalid request format, check the request parameters';
    case ErrorCode.MCP_METHOD_NOT_FOUND:
      return 'The requested method does not exist, check the method name';
    case ErrorCode.MCP_PARSE_ERROR:
      return 'The message could not be parsed, check the data format';
    case ErrorCode.INTERNAL_ERROR:
      return ` Internal error: ${error.message}`;
    default:
      return ` Operation failed: ${error.message}`;
  }
};

export default McpError;
