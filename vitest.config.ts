import { readdirSync } from 'node:fs';
import { join } from 'node:path';
import { fileURLToPath } from 'node:url';
import { playwright } from '@vitest/browser-playwright';
import { defineConfig } from 'vitest/config';

const root = fileURLToPath(new URL('.', import.meta.url));

/**
 * Cross-package resolution reads source, not dist, so `pnpm test` never depends
 * on a build. Kept in step with the `paths` block in tsconfig.json - if these
 * two disagree, tests and typecheck are looking at different code.
 */
function workspaceAliases(): Record<string, string> {
  const packagesDir = join(root, 'packages');
  const alias: Record<string, string> = {};
  for (const name of readdirSync(packagesDir)) {
    alias[`@pptx-studio/${name}`] = join(packagesDir, name, 'src/index.ts');
  }
  return alias;
}

export default defineConfig({
  resolve: { alias: workspaceAliases() },
  // Scan every package source up front. Left to itself Vite discovers a
  // runtime dependency on first import inside a browser test, re-optimises and
  // reloads mid-run, which Vitest reports as a source of flaky and duplicated
  // tests. `entries` rather than `include`, because these dependencies resolve
  // from each package's own node_modules and not from the workspace root.
  optimizeDeps: { entries: ['packages/*/src/**/*.ts'] },
  // Vitest gives Node's workers and the browser's pages a whole machine each, and runs projects of
  // one `groupOrder` together: the browser's go first and Node's after them (ADR 0069).
  test: {
    projects: [
      {
        // The core packages ship to a browser. Under jsdom, `node:fs` resolves
        // and a Node API leak stays invisible until a user opens a tab; under
        // real Chromium it throws. That is the whole reason for browser mode.
        test: {
          name: 'core',
          include: ['packages/*/src/**/*.test.ts'],
          // `cli` is the one package that is Node by design. Under Chromium its
          // first `node:fs` import throws, which is the browser project working
          // as intended rather than a reason to loosen it.
          exclude: ['packages/cli/**'],
          browser: {
            provider: playwright(),
            enabled: true,
            headless: true,
            instances: [{ browser: 'chromium' }],
          },
        },
      },
      {
        // The CLI is layer 6: Node, filesystem, streams. It is the only
        // package excluded from the browser project above.
        test: {
          name: 'cli',
          environment: 'node',
          include: ['packages/cli/src/**/*.test.ts'],
          sequence: { groupOrder: 1 },
        },
      },
      {
        // apps/ is the Worker boundary and the download path - the half of the
        // export that no package can reach, because nothing in packages/ is
        // allowed to know a File or a Blob exists. Chromium, like core, and for
        // a stronger reason: this is the environment the code is for.
        //
        // These tests fetch decks out of corpus/ over Vite's own dev server,
        // which is the one thing a package test cannot do - browser mode has no
        // filesystem, so the writer's suite works on synthetic packages and the
        // committed corpus is only reachable from here.
        test: {
          name: 'apps',
          include: ['apps/*/src/**/*.test.ts'],
          browser: {
            provider: playwright(),
            enabled: true,
            headless: true,
            instances: [{ browser: 'chromium' }],
          },
        },
      },
      {
        // tools/ is Node-side by definition: it reads the filesystem and the
        // workspace manifests.
        test: {
          name: 'tools',
          environment: 'node',
          include: ['tools/**/*.test.ts'],
          sequence: { groupOrder: 1 },
        },
      },
    ],
  },
});
