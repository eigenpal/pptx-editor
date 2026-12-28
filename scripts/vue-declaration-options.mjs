// Compiler options for the declaration builds of the Vue entries.
//
// TypeScript writes the inferred type of a component in terms of Vue's own helper types. Those
// helpers change between Vue 3.5 releases: the types of a late release name type parameters
// that 3.5.0 does not have, and an application that checks its libraries (`skipLibCheck: false`)
// then fails. The declaration builds infer against the last Vue 3.3 types, as in DOCX Editor.
// Every later release reads them. The bundles and the emitted imports still use the host's Vue.

import { createRequire } from 'node:module';
import { dirname, join } from 'node:path';
import { fileURLToPath } from 'node:url';
import ts from 'typescript';

const useId = fileURLToPath(new URL('./vue-declaration-use-id.d.ts', import.meta.url));

/**
 * @param {string | URL} configUrl the calling tsup config's `import.meta.url`
 * @param {string} tsconfig the config of the Vue program, next to the tsup config
 */
export function vueDeclarationOptions(configUrl, tsconfig = 'tsconfig.json') {
  const directory = dirname(fileURLToPath(configUrl));
  const { config, error } = ts.readConfigFile(join(directory, tsconfig), ts.sys.readFile);
  if (error) throw new Error(ts.flattenDiagnosticMessageText(error.messageText, '\n'));
  // With the values of the `extends` base.
  const { options } = ts.parseJsonConfigFileContent(config, ts.sys, directory);

  const dom = createRequire(import.meta.url).resolve(
    'vue-declaration-runtime/dist/runtime-dom.d.ts'
  );
  const core = createRequire(dom).resolve('@vue/runtime-core/dist/runtime-core.d.ts');
  const fromCore = createRequire(core);
  return {
    types: [...(options.types ?? []), useId],
    paths: {
      ...options.paths,
      // The path of the real file, so that TypeScript writes `vue` for it in the declarations.
      vue: [dom],
      // Vue's JSX types import these packages directly. One program must read one version of each.
      '@vue/runtime-dom': [dom],
      '@vue/runtime-core': [core],
      '@vue/reactivity': [fromCore.resolve('@vue/reactivity/dist/reactivity.d.ts')],
      '@vue/shared': [fromCore.resolve('@vue/shared/dist/shared.d.ts')],
    },
  };
}
