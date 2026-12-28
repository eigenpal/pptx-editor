#!/usr/bin/env node
//
// Installs the packages the way a consumer does: from tarballs, into empty projects, with npm
// resolving what it finds inside them. Ported from docx-editor/scripts/check-consumer-install.mjs
// at eigenpal/docx-editor@01cffaf2, sized for PPTX Editor. It checks:
//
// - A React app (TypeScript, Vite) that imports every public subpath. It type-checks, builds,
//   emits HarfBuzz's WASM and a stylesheet scoped to the editor, and renders a slide in Chromium.
//   Bun's bundler builds the same app.
// - A Vue app (TypeScript, Vite) that type-checks, builds, and renders a slide in Chromium.
// - A Next.js app that builds with webpack and with Turbopack and renders on the server, from a
//   client component and from a server component. Chromium shows the slide of both pages.
// - The same app on the oldest supported Next.js 16, whose Turbopack parses CSS more strictly.
// - The oldest supported React and Vue: one copy of each package, a server render, and Vue
//   declarations that compile with library checks on.
// - The editor installs without the PDF converter. After the editor apps pass, the React app
//   installs `pptx-to-pdf` and exports a PDF under Node. `editor-api` loads under Node.
//
// This is the only check that reads a published manifest instead of a workspace one, so it
// is the only place where a `workspace:` range, a missing `exports` subpath, a `files` list
// that drops a needed file, a peer range that the pending release breaks, or a WASM asset
// that a bundler cannot find fails before a user sees it.
//
// Needs built packages (`bun run build:packages`) and network access to the npm registry.
// Usage: node scripts/check-consumer-install.mjs [--keep]
// (or KEEP_CONSUMER_INSTALL_TEMP=1, as in DOCX Editor).
import {
  cpSync,
  existsSync,
  mkdtempSync,
  mkdirSync,
  readFileSync,
  readdirSync,
  rmSync,
  writeFileSync,
} from 'node:fs';
import { tmpdir } from 'node:os';
import path from 'node:path';
import { spawn } from 'node:child_process';
import { PACKAGES } from './lib-packages.mjs';
import { cssScopeErrors } from './check-css-scope.mjs';
import { availablePort, stopServer } from './consumer-server.mjs';

const ROOT = path.resolve(import.meta.dirname, '..');
const keep = process.argv.includes('--keep') || process.env.KEEP_CONSUMER_INSTALL_TEMP === '1';
const tempRoot = mkdtempSync(path.join(tmpdir(), 'pptx-editor-consumer-'));
const stageDir = path.join(tempRoot, 'staged');
const packDir = path.join(tempRoot, 'packs');
const reactDir = path.join(tempRoot, 'react-app');
const vueDir = path.join(tempRoot, 'vue-app');
const nextDir = path.join(tempRoot, 'next-app');
const nextFloorDir = path.join(tempRoot, 'next-floor-app');
// Pinned so that a new Next.js release cannot fail a release gate unannounced. 16.4.6 is the
// newest release older than the 7-day install window on 2026-12-01; Turbopack is its default.
const NEXT_VERSION = '16.4.6';
// The last 16.0 release. Its Turbopack fails the build on a pseudo-element that it does not know.
const NEXT_FLOOR_VERSION = '16.0.11';
// Its types do not declare plain `.css` imports, which TypeScript 6 checks by default. A project
// from that time has TypeScript 5.
const NEXT_FLOOR_TYPESCRIPT = '5.9.3';
const NEXT_ENV = { NEXT_TELEMETRY_DISABLED: '1' };
const nextBin = (dir) => path.join(dir, 'node_modules/next/dist/bin/next');
// The floors of the adapters' peer ranges.
const REACT_FLOOR_VERSION = '18.0.0';
const VUE_FLOOR_VERSION = '3.5.0';
// The PDF converter and the packages that only it brings. An editor install has none of them.
const CONVERTER = '@pptx-editor.dev/pptx-to-pdf';
const CONVERTER_ONLY = [CONVERTER, 'pdf-lib', 'fontkit'];

const readJson = (file) => JSON.parse(readFileSync(file, 'utf8'));

function spawnOnce(command, args, cwd, env) {
  return new Promise((resolve, reject) => {
    const child = spawn(command, args, {
      cwd,
      env: { ...process.env, ...env },
      stdio: ['ignore', 'pipe', 'pipe'],
    });
    let stdout = '';
    let stderr = '';
    child.stdout.setEncoding('utf8').on('data', (chunk) => (stdout += chunk));
    child.stderr.setEncoding('utf8').on('data', (chunk) => (stderr += chunk));
    child.on('error', reject);
    child.on('close', (status) => resolve({ status, stdout, stderr }));
  });
}

async function run(command, args, cwd, env) {
  let result = await spawnOnce(command, args, cwd, env);
  // CI can install from a restored cache. A cached packument older than a dependency's newest
  // release fails with ETARGET, so one retry asks the registry (as DOCX Editor does).
  if (result.status !== 0 && command === 'npm' && args[0] === 'install') {
    console.warn('npm install failed; retrying once with --prefer-online.');
    result = await spawnOnce(command, [...args, '--prefer-online'], cwd, env);
  }
  if (result.status !== 0) {
    process.stderr.write(result.stdout);
    process.stderr.write(result.stderr);
    throw new Error(`${command} ${args.join(' ')} failed with exit code ${result.status}`);
  }
  return result.stdout;
}

const NPM_INSTALL = ['install', '--no-audit', '--no-fund', '--loglevel=error'];

// The versions that the pending release publishes. CI runs this check before `changeset
// version`, so stage the version that each pending changeset gives, for the whole fixed group,
// and the internal ranges that `changeset version` rewrites. Otherwise a peer floor for the
// pending release is never tested against matching tarballs. A canary run versions first, so
// it has no pending changesets and packs the versions as they are.
const bumpRank = { patch: 1, minor: 2, major: 3 };

function nextVersion(version, bump) {
  const [major, minor, patch] = version.split('.').map(Number);
  if (bump === 'major') return `${major + 1}.0.0`;
  if (bump === 'minor') return `${major}.${minor + 1}.0`;
  return `${major}.${minor}.${patch + 1}`;
}

function pendingVersions() {
  const changesetDir = path.join(ROOT, '.changeset');
  const bumps = new Map();
  for (const file of readdirSync(changesetDir).filter((name) => name.endsWith('.md'))) {
    const frontmatter = /^---\n([\s\S]*?)\n---/.exec(
      readFileSync(path.join(changesetDir, file), 'utf8')
    )?.[1];
    if (!frontmatter) continue;
    for (const [, name, bump] of frontmatter.matchAll(
      /^['"]?(@pptx-editor\.dev\/[^'":]+)['"]?: (patch|minor|major)$/gm
    )) {
      const current = bumps.get(name);
      if (!current || bumpRank[bump] > bumpRank[current]) bumps.set(name, bump);
    }
  }
  for (const group of readJson(path.join(changesetDir, 'config.json')).fixed ?? []) {
    const groupBump = group
      .map((name) => bumps.get(name))
      .filter(Boolean)
      .sort((a, b) => bumpRank[b] - bumpRank[a])[0];
    if (groupBump) for (const name of group) bumps.set(name, groupBump);
  }
  const versions = new Map();
  for (const pkg of PACKAGES) {
    const { version } = readJson(path.join(ROOT, pkg.root, 'package.json'));
    const bump = bumps.get(pkg.name);
    versions.set(pkg.name, bump ? nextVersion(version, bump) : version);
  }
  return versions;
}

// Whether a `~x.y.z`, `^x.y.z`, or exact range takes a version, without a semver dependency.
// Only these forms appear in the internal ranges. Any other form counts as not satisfied, so
// the staging rewrites it, as `changeset version` does.
function rangeSatisfies(range, version) {
  const match = /^([~^]?)(\d+)\.(\d+)\.(\d+)$/.exec(range);
  if (!match) return false;
  const [, op, ...floor] = match;
  const [a, b, c] = floor.map(Number);
  const [x, y, z] = version.split('.').map(Number);
  const atLeast = x > a || (x === a && (y > b || (y === b && z >= c)));
  if (!atLeast) return false;
  if (op === '') return x === a && y === b && z === c;
  if (op === '~' || a === 0) return x === a && y === b;
  return x === a;
}

const versions = pendingVersions();

// Stage each package as it would be published. `changeset publish` runs `npm publish`, which
// copies a `workspace:` range into the tarball unchanged, so such a range fails here instead
// of being rewritten.
const tarballs = new Map();
mkdirSync(packDir, { recursive: true });
for (const pkg of PACKAGES) {
  const source = path.join(ROOT, pkg.root);
  if (!existsSync(path.join(source, 'dist'))) throw new Error(`${pkg.name}: build first`);
  const target = path.join(stageDir, pkg.slug);
  cpSync(source, target, {
    recursive: true,
    filter: (file) => !file.includes(`${path.sep}node_modules`),
  });
  const manifest = readJson(path.join(target, 'package.json'));
  for (const field of ['dependencies', 'peerDependencies', 'optionalDependencies']) {
    for (const [name, range] of Object.entries(manifest[field] ?? {})) {
      if (String(range).startsWith('workspace:'))
        throw new Error(`${pkg.name}: ${field} lists ${name}@${range}; npm publishes it as it is`);
      const pending = versions.get(name);
      if (pending && !rangeSatisfies(range, pending))
        manifest[field][name] = `${/^[~^]/.exec(range)?.[0] ?? ''}${pending}`;
    }
  }
  manifest.version = versions.get(pkg.name);
  delete manifest.devDependencies;
  writeFileSync(path.join(target, 'package.json'), `${JSON.stringify(manifest, null, 2)}\n`);
  const packed = await run('npm', ['pack', '--silent', '--pack-destination', packDir], target);
  tarballs.set(pkg.name, path.join(packDir, packed.trim().split('\n').pop()));
}
const editorTarballs = Object.fromEntries(
  [...tarballs].filter(([name]) => name !== CONVERTER).map(([name, file]) => [name, `file:${file}`])
);

// The versions that the consumer apps install: the ones this repository builds and tests with.
const manifests = ['package.json', 'packages/vue/package.json', 'examples/nextjs/package.json'].map(
  (file) => readJson(path.join(ROOT, file))
);
function dep(name) {
  for (const manifest of manifests) {
    const range = manifest.dependencies?.[name] ?? manifest.devDependencies?.[name];
    if (range) return range;
  }
  throw new Error(`no version of ${name} in this repository`);
}

function writeApp(dir, files) {
  for (const [file, content] of Object.entries(files)) {
    mkdirSync(path.dirname(path.join(dir, file)), { recursive: true });
    writeFileSync(
      path.join(dir, file),
      typeof content === 'string' ? content : `${JSON.stringify(content, null, 2)}\n`
    );
  }
}

const tsconfig = (extra) => ({
  compilerOptions: {
    strict: true,
    target: 'ES2022',
    lib: ['ES2022', 'DOM', 'DOM.Iterable'],
    module: 'ESNext',
    moduleResolution: 'Bundler',
    skipLibCheck: true,
    noEmit: true,
    ...extra,
  },
  include: ['src'],
});

// Every public subpath of the editor packages. A subpath that stops being exported, or whose
// `types` file is missing, fails the app's type check and build.
const SURFACE_IMPORTS = `import * as Engine from '@pptx-editor.dev/core';
import * as EngineContracts from '@pptx-editor.dev/core/contracts';
import * as EngineStore from '@pptx-editor.dev/core/store';
import * as EngineCascade from '@pptx-editor.dev/core/cascade';
import * as EngineLayout from '@pptx-editor.dev/core/layout';
import * as EngineAutomation from '@pptx-editor.dev/core/automation';
import * as EngineOutput from '@pptx-editor.dev/core/output';
import * as EngineEditor from '@pptx-editor.dev/core/editor';
import * as I18n from '@pptx-editor.dev/i18n';
import * as I18nJa from '@pptx-editor.dev/i18n/ja';
import * as I18nKo from '@pptx-editor.dev/i18n/ko';
import * as I18nZhCn from '@pptx-editor.dev/i18n/zh-CN';
import * as EditorApi from '@pptx-editor.dev/editor-api/browser';
import * as Pro from '@pptx-editor.dev/pro';
import * as ProDrawing from '@pptx-editor.dev/pro/drawing';
`;
const surfaceCheck = (adapterPro) => `const surfaces: readonly unknown[] = [
  Engine, EngineContracts, EngineStore, EngineCascade, EngineLayout, EngineAutomation,
  EngineOutput, EngineEditor, I18n, I18nJa, I18nKo, I18nZhCn, EditorApi, Pro, ProDrawing,
  ${adapterPro},
];
console.assert(surfaces.every((entry) => typeof entry === 'object' && entry !== null));
`;

const failures = [];
try {
  // React: the README's app, in TypeScript, with every public subpath.
  writeApp(reactDir, {
    'package.json': {
      name: 'pptx-editor-react-consumer',
      private: true,
      type: 'module',
      dependencies: {
        ...editorTarballs,
        react: dep('react'),
        'react-dom': dep('react-dom'),
      },
      devDependencies: {
        vite: dep('vite'),
        '@vitejs/plugin-react': dep('@vitejs/plugin-react'),
        typescript: dep('typescript'),
        '@types/react': dep('@types/react'),
        '@types/react-dom': dep('@types/react-dom'),
      },
    },
    'vite.config.ts':
      "import { defineConfig } from 'vite';\nimport react from '@vitejs/plugin-react';\n\nexport default defineConfig({ plugins: [react()] });\n",
    'index.html':
      '<!doctype html><html><head><meta charset="UTF-8" /></head><body><div id="app" style="height:100vh"></div><script type="module" src="/src/main.tsx"></script></body></html>\n',
    'tsconfig.json': tsconfig({ jsx: 'react-jsx', types: ['vite/client'] }),
    'src/main.tsx': `import { createRoot } from 'react-dom/client';
import { PptxEditor } from '@pptx-editor.dev/react';
import * as ProReact from '@pptx-editor.dev/pro/react';
${SURFACE_IMPORTS}import '@pptx-editor.dev/react/styles.css';

${surfaceCheck('ProReact')}
const bytes = new Uint8Array(await (await fetch('/sample.pptx')).arrayBuffer());
createRoot(document.getElementById('app')!).render(<PptxEditor document={bytes} mode="edit" />);
`,
  });

  // Vue: the same app with the Vue adapter.
  writeApp(vueDir, {
    'package.json': {
      name: 'pptx-editor-vue-consumer',
      private: true,
      type: 'module',
      dependencies: { ...editorTarballs, vue: dep('vue') },
      devDependencies: { vite: dep('vite'), typescript: dep('typescript') },
    },
    'index.html':
      '<!doctype html><html><head><meta charset="UTF-8" /></head><body><div id="app" style="height:100vh"></div><script type="module" src="/src/main.ts"></script></body></html>\n',
    'tsconfig.json': tsconfig({ types: ['vite/client'] }),
    'src/main.ts': `import { createApp, h } from 'vue';
import { PptxEditor } from '@pptx-editor.dev/vue';
import * as ProVue from '@pptx-editor.dev/pro/vue';
${SURFACE_IMPORTS}import '@pptx-editor.dev/vue/styles.css';

${surfaceCheck('ProVue')}
const bytes = new Uint8Array(await (await fetch('/sample.pptx')).arrayBuffer());
createApp({ render: () => h(PptxEditor, { document: bytes, mode: 'edit' }) }).mount('#app');
`,
  });
  for (const dir of [reactDir, vueDir])
    cpSync(
      path.join(ROOT, 'examples/vite/public/sample.pptx'),
      path.join(dir, 'public/sample.pptx')
    );

  for (const [label, dir] of [
    ['react', reactDir],
    ['vue', vueDir],
  ]) {
    await run('npm', NPM_INSTALL, dir);
    assertNoConverter(dir, label, failures);
    await run('npx', ['tsc', '-p', '.'], dir);
    await run('npx', ['vite', 'build', '--logLevel', 'warn'], dir);
    const assets = readdirSync(path.join(dir, 'dist', 'assets'));
    if (!assets.some((name) => name.endsWith('.wasm')))
      failures.push(`${label}: the Vite build emitted no .wasm asset (harfbuzzjs)`);
    checkCss(dir, assets, label, failures);
    await checkRender(dir, label, failures);
  }

  // Bun: the browser bundle must build. Bun does not emit `new URL(..., import.meta.url)`
  // assets, so a Bun app serves `@pptx-editor.dev/core/harfbuzz.wasm` itself and calls
  // `setHarfBuzzWasmUrl` (README.md); the export must exist for that.
  const bun = await spawnOnce(
    'bun',
    ['build', 'src/main.tsx', '--outdir', 'dist-bun', '--target', 'browser', '--splitting'],
    reactDir
  );
  if (bun.status !== 0) failures.push(`bun build failed: ${bun.stderr.trim().split('\n')[0]}`);
  const wasm = path.join(reactDir, 'node_modules/@pptx-editor.dev/core/dist/harfbuzz.wasm');
  if (!existsSync(wasm)) failures.push('the core package does not ship dist/harfbuzz.wasm');

  await checkNext(failures);
  // These apps are small and independent, so they run at the same time.
  await Promise.all([
    checkReactFloor(failures),
    checkVuePeer(VUE_FLOOR_VERSION, failures),
    checkVuePeer(dep('vue'), failures),
  ]);

  // Node: `editor-api` loads. Only now the converter installs, after the editor apps built
  // without it. The PDF must embed the packaged substitute fonts and draw the deck's text.
  await run(
    'node',
    [
      '--input-type=module',
      '--eval',
      `const { PptxEditor } = await import('@pptx-editor.dev/editor-api');
      if (typeof PptxEditor.createServer !== 'function') throw new Error('editor-api: no createServer');`,
    ],
    reactDir
  );
  await run('npm', [...NPM_INSTALL, tarballs.get(CONVERTER)], reactDir);
  cpSync(
    path.join(ROOT, 'examples/vite/public/showcase.pptx'),
    path.join(reactDir, 'showcase.pptx')
  );
  // PDF export under Node, as the pptx-to-pdf README tells users to write it. Every unit test
  // runs under Bun, whose `fetch` reads `file:` URLs; Node's does not, so only this run proves
  // that the packaged substitute fonts load and the PDF carries its text.
  writeFileSync(
    path.join(reactDir, 'export-pdf.mjs'),
    `import { readFile } from 'node:fs/promises';
import { exportPdf } from '@pptx-editor.dev/pptx-to-pdf';

if (process.versions.bun) throw new Error('run this under Node, not Bun');
const result = await exportPdf(await readFile('showcase.pptx'), { fidelityPolicy: 'best-effort' });
const pdf = Buffer.from(result.bytes).toString('latin1');
console.log(
  JSON.stringify({
    pages: result.pageCount,
    embeddedFonts: (pdf.match(/\\/FontFile2? /g) ?? []).length,
    substituteFaces: result.fontResolution.faces.filter((f) => f.origin === 'substitute').length,
    substituteFailures: result.fontResolution.substituteFailures,
    fontDiagnostics: result.diagnostics
      .filter((d) => d.code === 'font.missing' || d.code === 'font.substitute-failed')
      .map((d) => d.message),
  })
);
`
  );
  checkNodePdf(JSON.parse(await run('node', ['export-pdf.mjs'], reactDir)), failures);
} finally {
  if (keep) console.log(`Kept ${tempRoot}`);
  else rmSync(tempRoot, { recursive: true, force: true });
}

// The editor installs without the PDF converter: a host opts in to it separately.
function assertNoConverter(dir, label, out) {
  const installed = Object.keys(readJson(path.join(dir, 'package-lock.json')).packages ?? {});
  const converters = CONVERTER_ONLY.filter((name) =>
    installed.some((entry) => entry.endsWith(`node_modules/${name}`))
  );
  if (converters.length > 0)
    out.push(`${label}: the editor install includes converter packages: ${converters.join(', ')}`);
}

// The emitted stylesheet keeps the editor's scope: every rule starts with a `pptx-` class
// (scripts/check-css-scope.mjs). This reads the CSS that a bundler made from the published
// files, after `@import` resolution and minification.
function checkCss(dir, assets, label, out) {
  const css = assets
    .filter((name) => name.endsWith('.css'))
    .map((name) => readFileSync(path.join(dir, 'dist', 'assets', name), 'utf8'))
    .join('\n');
  if (css.trim() === '') {
    out.push(`${label}: the Vite build emitted no CSS`);
    return;
  }
  for (const error of cssScopeErrors(css)) out.push(`${label} css: ${error}`);
}

function checkNodePdf(report, out) {
  if (report.pages < 1) out.push('node pdf: the export has no pages');
  if (report.embeddedFonts < 1) out.push('node pdf: the PDF embeds no font, so it has no text');
  if (report.substituteFaces < 1) out.push('node pdf: no packaged substitute font loaded');
  for (const f of report.substituteFailures)
    out.push(
      `node pdf: a substitute font failed to load: ${f.family} (${f.file}): ${f.diagnostic}`
    );
  for (const message of report.fontDiagnostics) out.push(`node pdf: ${message}`);
}

async function checkRender(dir, label, out) {
  // Vite's own bin in its own process group. Through `npx`, killing the child on Linux left
  // the Vite server running, and its open stdout pipe kept this script alive until CI's timeout.
  const vite = path.join(dir, 'node_modules/vite/bin/vite.js');
  const port = String(await availablePort());
  const preview = spawn(
    process.execPath,
    [vite, 'preview', '--host', '127.0.0.1', '--port', port, '--strictPort'],
    { cwd: dir, stdio: 'pipe', detached: true }
  );
  try {
    await new Promise((resolve, reject) => {
      const timer = setTimeout(
        () => reject(new Error(`${label}: vite preview did not start`)),
        30_000
      );
      preview.stdout.on('data', (chunk) => {
        if (String(chunk).includes(port)) {
          clearTimeout(timer);
          resolve();
        }
      });
    });
    await checkPages([[label, `http://127.0.0.1:${port}/`]], out);
  } finally {
    await stopServer(preview);
  }
}

// Each page must show slide text in Chromium, with no page error and no console error.
async function checkPages(pages, out) {
  const { chromium } = await import('@playwright/test');
  const browser = await chromium.launch();
  try {
    for (const [label, url] of pages) {
      const page = await browser.newPage();
      const errors = [];
      page.on('pageerror', (error) => errors.push(error.message));
      page.on('console', (message) => {
        if (message.type() === 'error') errors.push(message.text());
      });
      await page.goto(url);
      try {
        await page.waitForSelector('.pptx-editor svg text', { timeout: 30_000 });
      } catch {
        out.push(`${label}: no slide text rendered within 30 s`);
      }
      for (const error of errors) out.push(`${label}: console error: ${error}`);
      await page.close();
    }
  } finally {
    await browser.close();
  }
}

// Next.js renders a client component on the server too, so it resolves every package with the
// `node` condition, where Vite takes `browser`. That is how 0.9.0 broke: the Node build of
// emf-converter 5.0.0 imported the optional `@napi-rs/canvas` addon with no bundler directive,
// and Turbopack (the default bundler since Next.js 16) refused to build any app that imported
// the engine. Build with both bundlers, without the optional addon, then serve the page,
// because a bundle can build and still fail when the server renders it. `core/output` holds
// the dynamic `import('emf-converter')` (packages/core/src/output/metafile-png.ts).
//
// `/` renders the editor from a client component. `/direct` is a server component: it reads the
// deck on the server, renders `PptxEditor`, and reads the package's constants. Without the
// `react-server` entry of the React package, that import evaluates `createContext` in the server
// module graph, where React does not have it, and the build fails.
async function checkNext(out) {
  const packages = Object.fromEntries(
    Object.entries(editorTarballs).filter(([name]) => !name.endsWith('/vue'))
  );
  writeNextApp(nextDir, NEXT_VERSION, dep('typescript'), packages);
  writeNextApp(nextFloorDir, NEXT_FLOOR_VERSION, NEXT_FLOOR_TYPESCRIPT, packages);
  await Promise.all([run('npm', NPM_INSTALL, nextDir), run('npm', NPM_INSTALL, nextFloorDir)]);
  assertNoConverter(nextDir, 'next', out);
  if (existsSync(path.join(nextDir, 'node_modules/@napi-rs/canvas')))
    out.push('next: @napi-rs/canvas is installed, so the check does not cover its absence');

  for (const dir of [nextDir, nextFloorDir])
    writeFileSync(
      path.join(dir, 'app/direct/page.tsx'),
      await directPage(dir, dir === nextFloorDir)
    );

  for (const [label, dir, args] of [
    [`${NEXT_VERSION} webpack`, nextDir, ['--webpack']],
    // Turbopack builds last in each app, so `next start` serves its output.
    [`${NEXT_VERSION} turbopack`, nextDir, []],
    [`${NEXT_FLOOR_VERSION} turbopack`, nextFloorDir, []],
  ]) {
    const build = await spawnOnce(
      process.execPath,
      [nextBin(dir), 'build', ...args],
      dir,
      NEXT_ENV
    );
    if (build.status !== 0) {
      const log = `${build.stdout}${build.stderr}`.trim().split('\n');
      out.push(`next ${label}: the build failed:\n${log.slice(-25).join('\n')}`);
    } else if (args.length === 0) await checkNextServer(`next ${label}`, dir, out);
  }
}

// The constants come from the installed package, so that a new one joins the check by itself.
// Next.js 16.0 to 16.3 cannot prerender a page that passes the bytes of a deck to any client
// component (a detached `ArrayBuffer`), so `perRequest` renders the page on each request.
async function directPage(dir, perRequest) {
  const constants = JSON.parse(
    await run(
      process.execPath,
      [
        '--input-type=module',
        '--eval',
        `import * as editor from '@pptx-editor.dev/react';
        console.log(JSON.stringify(Object.keys(editor).filter((key) => /^[A-Z][A-Z_0-9]*$/.test(key))));`,
      ],
      dir
    )
  ).join(', ');
  return `import { readFile } from 'node:fs/promises';
${perRequest ? "import { connection } from 'next/server';\n" : ''}import { PptxEditor, ${constants} } from '@pptx-editor.dev/react';

export default async function Page() {
${perRequest ? '  await connection();\n' : ''}  const values = { ${constants} };
  const document = new Uint8Array(await readFile('public/sample.pptx'));
  return (
    <main data-values={JSON.stringify(values)} style={{ height: '100vh' }}>
      <PptxEditor document={document} mode="edit" />
    </main>
  );
}
`;
}

function writeNextApp(dir, version, typescript, packages) {
  writeApp(dir, {
    'package.json': {
      name: 'pptx-editor-next-consumer',
      private: true,
      dependencies: {
        ...packages,
        next: version,
        react: dep('react'),
        'react-dom': dep('react-dom'),
      },
      devDependencies: {
        typescript,
        '@types/react': dep('@types/react'),
        '@types/react-dom': dep('@types/react-dom'),
        '@types/node': dep('@types/node'),
      },
    },
    'tsconfig.json': {
      compilerOptions: {
        strict: true,
        target: 'ES2022',
        lib: ['dom', 'dom.iterable', 'esnext'],
        module: 'ESNext',
        moduleResolution: 'Bundler',
        jsx: 'react-jsx',
        noEmit: true,
        isolatedModules: true,
        esModuleInterop: true,
        resolveJsonModule: true,
        skipLibCheck: true,
        plugins: [{ name: 'next' }],
      },
      include: ['next-env.d.ts', '**/*.ts', '**/*.tsx', '.next/types/**/*.ts'],
      exclude: ['node_modules'],
    },
    'app/layout.tsx': `import type { ReactNode } from 'react';
import '@pptx-editor.dev/core/styles/editor.css';

export default function RootLayout({ children }: { children: ReactNode }) {
  return (
    <html lang="en">
      <body>{children}</body>
    </html>
  );
}
`,
    'app/editor.tsx': `'use client';
import { PptxEditor, usePptxSource } from '@pptx-editor.dev/react';
import * as ProReact from '@pptx-editor.dev/pro/react';
${SURFACE_IMPORTS}
${surfaceCheck('ProReact')}
export default function Editor() {
  const { document } = usePptxSource('/sample.pptx');
  return <PptxEditor document={document} mode="edit" />;
}
`,
    'app/page.tsx': `import Editor from './editor';

export default function Page() {
  return (
    <main data-consumer="next" style={{ height: '100vh' }}>
      <Editor />
    </main>
  );
}
`,
  });
  mkdirSync(path.join(dir, 'app/direct'));
  cpSync(path.join(ROOT, 'examples/vite/public/sample.pptx'), path.join(dir, 'public/sample.pptx'));
}

// The server must answer 200 with the editor's own markup; a crash in server rendering answers
// 500. Then both pages must show the slide in Chromium.
async function checkNextServer(label, dir, out) {
  const port = await availablePort();
  const server = spawn(
    process.execPath,
    [nextBin(dir), 'start', '--hostname', '127.0.0.1', '--port', String(port)],
    { cwd: dir, env: { ...process.env, ...NEXT_ENV }, stdio: 'pipe', detached: true }
  );
  let log = '';
  server.stdout.on('data', (chunk) => (log += chunk));
  server.stderr.on('data', (chunk) => (log += chunk));
  const origin = `http://127.0.0.1:${port}`;
  const problems = [];
  try {
    const deadline = Date.now() + 60_000;
    let first;
    while (!first && Date.now() < deadline && server.exitCode === null) {
      first = await fetch(`${origin}/`).catch(() => undefined);
      if (!first) await new Promise((resolve) => setTimeout(resolve, 250));
    }
    if (!first) problems.push('did not serve the page within 60 s');
    else {
      const routes = [
        ['/', first, ['data-consumer="next"', 'pptx-toolbar', 'pptx-loading']],
        [
          '/direct',
          await fetch(`${origin}/direct`),
          ['data-values="{', 'pptx-toolbar', 'pptx-loading'],
        ],
      ];
      for (const [route, response, markup] of routes) {
        const html = await response.text();
        if (response.status !== 200) problems.push(`${route} answered ${response.status}`);
        for (const part of markup)
          if (!html.includes(part)) problems.push(`${route} has no server-rendered ${part}`);
      }
    }
    if (problems.length === 0)
      await checkPages(
        ['/', '/direct'].map((route) => [`${label} ${route}`, `${origin}${route}`]),
        out
      );
  } finally {
    await stopServer(server);
  }
  if (problems.length > 0)
    out.push(`${label}: ${problems.join('; ')}\n${log.trim().split('\n').slice(-25).join('\n')}`);
}

// An install with the peer at `version`. The one copy of each package proves that no peer range
// makes npm add a second engine or framework.
async function installPeer(slug, frameworks, version, adapter, out) {
  const dir = path.join(tempRoot, slug);
  const editor = ['core', 'i18n', 'pro', adapter].map((name) => `@pptx-editor.dev/${name}`);
  writeApp(dir, { 'package.json': { name: slug, private: true, type: 'module' } });
  await run(
    'npm',
    [
      ...NPM_INSTALL,
      '--ignore-scripts',
      ...frameworks.map((name) => `${name}@${version}`),
      ...editor.map((name) => tarballs.get(name)),
    ],
    dir
  );
  const installed = Object.keys(readJson(path.join(dir, 'package-lock.json')).packages);
  for (const name of [...frameworks, ...editor]) {
    const copies = installed.filter((entry) => entry.endsWith(`node_modules/${name}`)).length;
    if (copies !== 1) out.push(`${slug}: expected one copy of ${name}, got ${copies}`);
  }
  return dir;
}

// The server render of the oldest React, before any client effect can run.
async function checkReactFloor(out) {
  const slug = `react-${REACT_FLOOR_VERSION}`;
  const dir = await installPeer(slug, ['react', 'react-dom'], REACT_FLOOR_VERSION, 'react', out);
  const html = await run(
    process.execPath,
    [
      '--input-type=module',
      '--eval',
      `import { createElement } from 'react';
      import { renderToString } from 'react-dom/server';
      import { PptxEditor } from '@pptx-editor.dev/react';
      import * as pro from '@pptx-editor.dev/pro/react';
      if (Object.keys(pro).length === 0) throw new Error('pro/react has no exports');
      console.log(renderToString(createElement(PptxEditor, { mode: 'edit' })));`,
    ],
    dir,
    { NODE_ENV: 'production' }
  );
  for (const part of ['pptx-toolbar', 'pptx-loading'])
    if (!html.includes(part)) out.push(`${slug}: the server render has no ${part}`);
}

// The Vite app skips library checks. Here the declarations compile with them on, and they must
// still enforce a prop type: TypeScript turns a declaration that Vue cannot read into `any`.
async function checkVuePeer(version, out) {
  const slug = `vue-${version.replace(/[^\d.]/g, '')}${version === VUE_FLOOR_VERSION ? '' : '-latest'}`;
  const dir = await installPeer(slug, ['vue'], version, 'vue', out);
  const imports = `import { FontDialog, PptxEditor } from '@pptx-editor.dev/vue';
import * as pro from '@pptx-editor.dev/pro/vue';
if (!PptxEditor || !FontDialog || Object.keys(pro).length === 0) throw new Error('Missing Vue export');
`;
  const html = await run(
    process.execPath,
    [
      '--input-type=module',
      '--eval',
      `${imports}
      import { createSSRApp, h } from 'vue';
      import { renderToString } from 'vue/server-renderer';
      console.log(await renderToString(createSSRApp({ render: () => h(PptxEditor, { mode: 'edit' }) })));`,
    ],
    dir,
    { NODE_ENV: 'production' }
  );
  for (const part of ['pptx-toolbar', 'pptx-loading'])
    if (!html.includes(part)) out.push(`${slug}: the server render has no ${part}`);
  writeApp(dir, {
    'tsconfig.json': { ...tsconfig({ skipLibCheck: false, types: [] }), include: ['probe.ts'] },
    'probe.ts': `${imports}
type Props = InstanceType<typeof FontDialog>['$props'];
const required = { open: true, onClose: () => {} };
export const good: Props = { ...required, className: 'font' };
// @ts-expect-error The declarations must still enforce the prop type.
export const bad: Props = { ...required, className: 42 };
`,
  });
  const tsc = path.join(ROOT, 'node_modules/typescript/bin/tsc');
  const types = await spawnOnce(process.execPath, [tsc, '-p', '.', '--pretty', 'false'], dir);
  if (types.status !== 0) {
    const errors = types.stdout.split('\n').filter((line) => line.includes('error TS'));
    out.push(`${slug}: ${errors.length} declaration errors:\n${errors.slice(0, 5).join('\n')}`);
  }
}

if (failures.length > 0) {
  console.error(failures.join('\n'));
  process.exit(1);
}
console.log(
  `Consumer install (${versions.get('@pptx-editor.dev/core')}): the React and Vue apps type-check, build without the PDF converter, keep the CSS scoped, and render a slide. The Bun bundle builds. The Next.js apps build with webpack and Turbopack and render on the server and in Chromium, from client and server components. The oldest supported React and Vue render on the server, and the Vue declarations compile. editor-api loads, and the PDF export embeds its fonts under Node.`
);
