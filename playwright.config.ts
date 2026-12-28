import { existsSync } from 'node:fs';
import { homedir } from 'node:os';
import { join, relative } from 'node:path';
import { defineConfig, devices } from '@playwright/test';
import { webkit } from 'playwright-core';

const PORT = 8791;

function webkitLaunchOptions() {
  let expected: string;
  try {
    expected = webkit.executablePath();
  } catch {
    return {};
  }
  if (existsSync(expected)) return {};
  if (process.platform !== 'darwin') return {};
  const caches = join(homedir(), 'Library', 'Caches');
  const suffix = relative(join(caches, 'ms-playwright'), expected);
  if (!suffix.startsWith('webkit-')) return {};
  const executablePath = join(caches, 'pi-browsers', suffix);
  return existsSync(executablePath) ? { executablePath } : {};
}

export default defineConfig({
  testDir: 'tests/browser',
  timeout: 60_000,
  fullyParallel: true,
  forbidOnly: !!process.env.CI,
  retries: 0,
  reporter: 'list',
  use: {
    baseURL: `http://127.0.0.1:${PORT}`,
  },
  projects: [
    {
      name: 'webkit',
      use: {
        ...devices['Desktop Safari'],
        launchOptions: webkitLaunchOptions(),
      },
    },
  ],
  webServer: {
    command: 'bun tests/browser/static-server.mjs',
    url: `http://127.0.0.1:${PORT}/tests/browser/harness.html`,
    reuseExistingServer: !process.env.CI,
  },
});
