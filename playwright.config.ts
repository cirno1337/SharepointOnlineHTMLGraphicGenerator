import { defineConfig } from '@playwright/test';

// Three builds are served: the default build (LiveData features OFF), a build with both experimental flags ON, and a
// build with ONLY List LiveData ON (the T05-06 configuration), each in its own output directory.
export default defineConfig({
  testDir: 'e2e',
  projects: [
    { name: 'default', testMatch: /studio\.spec\.ts/, use: { baseURL: 'http://localhost:4173' } },
    { name: 'live', testMatch: /livedata\.spec\.ts/, use: { baseURL: 'http://localhost:4174' } },
    { name: 'data', testMatch: /(^|[\\/])data\.spec\.ts$/, use: { baseURL: 'http://localhost:4173' } },
    { name: 'components', testMatch: /(^|[\\/])components\.spec\.ts$/, use: { baseURL: 'http://localhost:4173' } },
    { name: 'bridge', testMatch: /(^|[\\/])bridge\.spec\.ts$/, use: { baseURL: 'http://localhost:4173' } },
    { name: 'listlive', testMatch: /(^|[\\/])listlive\.spec\.ts$/, use: { baseURL: 'http://localhost:4174' } },
    { name: 'editor', testMatch: /(^|[\\/])editor\.spec\.ts$/, use: { baseURL: 'http://localhost:4173' } },
    { name: 'assets', testMatch: /(^|[\\/])assets\.spec\.ts$/, use: { baseURL: 'http://localhost:4173' } },
    { name: 'visual', testMatch: /(^|[\\/])visual\.spec\.ts$/, use: { baseURL: 'http://localhost:4173' } },
    { name: 'theme', testMatch: /(^|[\\/])theme\.spec\.ts$/, use: { baseURL: 'http://localhost:4173' } },
    { name: 'select', testMatch: /(^|[\\/])select\.spec\.ts$/, use: { baseURL: 'http://localhost:4173' } },
    { name: 'authoring', testMatch: /(^|[\\/])authoring\.spec\.ts$/, use: { baseURL: 'http://localhost:4173' } },
    { name: 'listonly', testMatch: /(^|[\\/])listonly\.spec\.ts$/, use: { baseURL: 'http://localhost:4175' } },
  ],
  use: {
    // Optional: use a pre-installed Chromium (e.g. CI image) instead of Playwright's own download.
    launchOptions: process.env.PW_CHROMIUM_PATH ? { executablePath: process.env.PW_CHROMIUM_PATH } : {},
  },
  webServer: [
    {
      command: 'npm run build && npm run preview -- --port 4173 --strictPort --bypass-lock',
      url: 'http://localhost:4173',
      reuseExistingServer: true,
      timeout: 120_000,
    },
    {
      command: 'npm run build -- --outDir dist-live --emptyOutDir && npm run preview -- --outDir dist-live --port 4174 --strictPort --bypass-lock',
      url: 'http://localhost:4174',
      reuseExistingServer: true,
      timeout: 120_000,
      env: { VITE_EXPERIMENTAL_EXCEL_LIVE: 'true', VITE_EXPERIMENTAL_LIST_LIVE: 'true' },
    },
    {
      command: 'npm run build -- --outDir dist-listonly --emptyOutDir && npm run preview -- --outDir dist-listonly --port 4175 --strictPort --bypass-lock',
      url: 'http://localhost:4175',
      reuseExistingServer: true,
      timeout: 120_000,
      env: { VITE_EXPERIMENTAL_EXCEL_LIVE: 'false', VITE_EXPERIMENTAL_LIST_LIVE: 'true' },
    },
  ],
});
