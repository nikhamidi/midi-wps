/**
 * Input: log messages and context
 * Output: structured log output
 * Pos: MCP logging module. If you change this file, update this header and the README in its folder.
 * Logging helpers
 * Consistent logs make errors easier to trace
 */

import winston from 'winston';
import path from 'path';

/**
 * Log levels
 */
export enum LogLevel {
  ERROR = 'error',
  WARN = 'warn',
  INFO = 'info',
  DEBUG = 'debug',
}

/**
 * Custom log format
 */
const wangFormat = winston.format.printf(({ level, message, timestamp, ...meta }) => {
  const metaStr = Object.keys(meta).length ? ` | ${JSON.stringify(meta)}` : '';
  return `[${timestamp}] [${level.toUpperCase()}] ${message}${metaStr}`;
});

/**
 * Parse a boolean environment variable
 */
const isEnvTrue = (value?: string): boolean => {
  if (!value) return false;
  return ['1', 'true', 'yes', 'on'].includes(value.toLowerCase());
};

/**
 * Create the logger
 */
const createLogger = (name: string): winston.Logger => {
  const homeDir = process.env.HOME || process.env.USERPROFILE || require('os').homedir();
  const logDir = path.join(homeDir, '.wps-office-mcp', 'logs');
  // MCP uses stdio by default, so stdout must stay clean. Console logs are only written when turned on explicitly
  const enableConsoleLog = isEnvTrue(process.env.MCP_CONSOLE_LOG);
  const transports: winston.transport[] = [
    // File output - errors go to a separate file
    new winston.transports.File({
      filename: path.join(logDir, 'error.log'),
      level: 'error',
    }),
    // All logs
    new winston.transports.File({
      filename: path.join(logDir, 'combined.log'),
    }),
  ];

  if (enableConsoleLog) {
    transports.unshift(
      new winston.transports.Console({
        format: winston.format.combine(
          winston.format.colorize({ all: true }),
          winston.format.timestamp({ format: 'YYYY-MM-DD HH:mm:ss' }),
          wangFormat
        ),
      })
    );
  }

  return winston.createLogger({
    level: process.env.LOG_LEVEL || 'info',
    format: winston.format.combine(
      winston.format.timestamp({ format: 'YYYY-MM-DD HH:mm:ss' }),
      winston.format.errors({ stack: true }),
      wangFormat
    ),
    defaultMeta: { service: name },
    transports,
  });
};

/**
 * Main logger for the MCP Server
 */
export const logger = createLogger('wps-mcp');

/**
 * Create a child logger for a module
 */
export const createChildLogger = (moduleName: string): winston.Logger => {
  return logger.child({ module: moduleName });
};

/**
 * Shortcut log functions
 */
export const log = {
  /**
   * Log an info message
   */
  info: (message: string, meta?: Record<string, unknown>): void => {
    logger.info(message, meta);
  },

  /**
   * Log a warning
   */
  warn: (message: string, meta?: Record<string, unknown>): void => {
    logger.warn(message, meta);
  },

  /**
   * Log an error
   */
  error: (message: string, error?: Error | unknown, meta?: Record<string, unknown>): void => {
    if (error instanceof Error) {
      logger.error(message, { ...meta, error: error.message, stack: error.stack });
    } else {
      logger.error(message, { ...meta, error });
    }
  },

  /**
   * Log a debug message
   */
  debug: (message: string, meta?: Record<string, unknown>): void => {
    logger.debug(message, meta);
  },
};

/**
 * Request logging
 */
export const logRequest = (
  method: string,
  params?: Record<string, unknown>
): void => {
  logger.info(`[REQUEST] ${method}`, { params });
};

/**
 * Response logging
 */
export const logResponse = (
  method: string,
  success: boolean,
  duration: number,
  data?: unknown
): void => {
  const level = success ? 'info' : 'error';
  logger.log(level, `[RESPONSE] ${method} - ${success ? 'SUCCESS' : 'FAILED'} (${duration}ms)`, {
    success,
    duration,
    ...(process.env.LOG_LEVEL === 'debug' ? { data } : {}),
  });
};

export default logger;
