/**
 * Input: WPS service address and check interval
 * Output: service status
 * Pos: WPS service keep-alive. If you change this file, update this header and the README in its folder.
 * WPS service keep-alive
 * Checks the built-in WPS HTTP service regularly and restarts it if it stops
 */

import axios from 'axios';
import { exec } from 'child_process';
import { log } from '../utils/logger';

const WPS_SERVICE_URL = 'http://127.0.0.1:58890';
const CHECK_INTERVAL = 5000; // 5 check every 5 seconds
const STARTUP_PROTOCOL = 'ksoWPSCloudSvr://start=RelayHttpServer';

let keepaliveTimer: NodeJS.Timeout | null = null;
let isStarting = false;

/**
 * Check whether the WPS service is running
 */
async function checkService(): Promise<boolean> {
  try {
    const res = await axios.post(`${WPS_SERVICE_URL}/version`, {}, { timeout: 2000 });
    return !!res.data;
  } catch {
    return false;
  }
}

/**
 * Start the built-in WPS HTTP service
 */
function startService(): Promise<void> {
  return new Promise((resolve) => {
    if (isStarting) {
      resolve();
      return;
    }
    isStarting = true;
    log.info('[Keepalive] Starting WPS relay service...');

    // Windows starts a custom protocol with the start command
    exec(`start "" "${STARTUP_PROTOCOL}"`, (error) => {
      if (error) {
        log.error('[Keepalive] Failed to start WPS service', error);
      }
      // Wait for the service to start
      setTimeout(() => {
        isStarting = false;
        resolve();
      }, 3000);
    });
  });
}

/**
 * Keep-alive loop
 */
async function keepaliveLoop(): Promise<void> {
  const isRunning = await checkService();
  if (!isRunning) {
    log.warn('[Keepalive] WPS service not running, restarting...');
    await startService();
  }
}

/**
 * Start the keep-alive service
 */
export function startKeepalive(): void {
  if (keepaliveTimer) {
    return;
  }
  log.info('[Keepalive] Starting WPS keepalive service');

  // Check once right away
  keepaliveLoop();

  // Check regularly
  keepaliveTimer = setInterval(keepaliveLoop, CHECK_INTERVAL);
}

/**
 * Stop the keep-alive service
 */
export function stopKeepalive(): void {
  if (keepaliveTimer) {
    clearInterval(keepaliveTimer);
    keepaliveTimer = null;
    log.info('[Keepalive] Stopped WPS keepalive service');
  }
}

/**
 * Make sure the WPS service is available before a call
 */
export async function ensureService(): Promise<boolean> {
  let retries = 3;
  while (retries > 0) {
    if (await checkService()) {
      return true;
    }
    await startService();
    retries--;
  }
  return false;
}

export { checkService };
