import { readFile, writeFile } from 'node:fs/promises';
import { defineConfig } from 'tsup';

interface Metafile {
  outputs: Record<string, { exports: string[] } | undefined>;
}

/**
 * Write the entry that React Server Components resolve (the `react-server` export condition).
 * It gives them the values of `server-values.ts`, and a client reference for every other export
 * of the package. The bundler drops a `"use client"` directive, and Next.js accepts only named
 * exports in a client file, so both files come from the export list of the finished build.
 */
async function serverEntry(): Promise<void> {
  const { outputs } = JSON.parse(await readFile('dist/metafile-esm.json', 'utf8')) as Metafile;
  const all = outputs['dist/index.js']?.exports ?? [];
  const server = outputs['dist/server-values.js']?.exports ?? [];
  const client = all.filter((name) => !server.includes(name)).sort();
  if (!client.includes('PptxEditor') || !server.length || !server.every((n) => all.includes(n)))
    throw new Error('The build has no complete export list for the server entry.');
  const names = (list: string[]) => `{\n${list.map((name) => `  ${name},\n`).join('')}}`;
  await writeFile(
    'dist/client.js',
    `'use client';\n\nexport ${names(client)} from './index.js';\n`
  );
  await writeFile(
    'dist/react-server.js',
    `export ${names(client)} from './client.js';\nexport ${names([...server].sort())} from './server-values.js';\n`
  );
}

// `core` stays external and a peer: the engine must resolve to ONE copy (shaper, caches).
export default defineConfig({
  entry: { index: 'src/index.ts', 'server-values': 'src/server-values.ts' },
  format: ['esm'],
  // `server-values` has no public entry of its own, so only the package root needs types.
  dts: { entry: { index: 'src/index.ts' } },
  clean: true,
  metafile: true,
  sourcemap: false,
  external: ['react', 'react-dom', /^@pptx-editor\.dev\//],
  onSuccess: serverEntry,
});
