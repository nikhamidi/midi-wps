/**
 * Input: runtime environment and start parameters
 * Output: MCP Server exports and start logs
 * Pos: MCP service entry module. If you change this file, update this header and the README in its folder.
 * WPS Office MCP Server - entry file
 * Lets AI control WPS Office
 *
 * How to start:
 * - Development: npm run dev
 * - Production: npm run build && npm start
 */

import { createMcpServer } from './server/mcp-server';
import { log, createChildLogger } from './utils/logger';

// Export all modules for external use
export { WpsMcpServer, createMcpServer } from './server/mcp-server';
export { ToolRegistry, toolRegistry, registerTool } from './server/tool-registry';
export { WpsClient, wpsClient } from './client/wps-client';
export { log, logger, createChildLogger } from './utils/logger';
export * from './utils/error';
export * from './types/tools';
export * from './types/wps';

/**
 * Main function - program entry
 */
async function main(): Promise<void> {
  const mainLogger = createChildLogger('Main');

  mainLogger.info('='.repeat(50));
  mainLogger.info('WPS Office MCP Server');
  mainLogger.info('WPS Office MCP Server');
  mainLogger.info('='.repeat(50));

  // Create the server
  const server = createMcpServer({
    name: 'wps-office-mcp',
    version: '1.0.0',
    debug: process.env.DEBUG === 'true',
  });

  // Graceful shutdown
  const gracefulShutdown = async (signal: string): Promise<void> => {
    mainLogger.info(`Received ${signal}, shutting down gracefully...`);

    try {
      await server.stop();
      mainLogger.info('Server stopped successfully');
      process.exit(0);
    } catch (error) {
      mainLogger.error('Error during shutdown', error);
      process.exit(1);
    }
  };

  // Listen for process signals
  process.on('SIGINT', () => gracefulShutdown('SIGINT'));
  process.on('SIGTERM', () => gracefulShutdown('SIGTERM'));

  // Handle uncaught exceptions
  process.on('uncaughtException', (error) => {
    mainLogger.error('Uncaught exception', error);
    process.exit(1);
  });

  process.on('unhandledRejection', (reason) => {
    mainLogger.error('Unhandled rejection', reason);
    process.exit(1);
  });

  try {
    // Start the server
    await server.start();

    const status = server.getStatus();
    mainLogger.info('Server is running', status);
    mainLogger.info('Waiting for MCP client connection...');

    // The server keeps running and waits for an MCP client
    // stdio transport keeps the process alive

  } catch (error) {
    mainLogger.error('Failed to start server', error);
    process.exit(1);
  }
}

// Start the server if run directly rather than imported
if (require.main === module) {
  main().catch((error) => {
    log.error('Fatal error', error);
    process.exit(1);
  });
}

export default main;
