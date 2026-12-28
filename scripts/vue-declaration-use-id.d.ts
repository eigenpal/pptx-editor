// The one Vue API that the packages use and that the Vue 3.3 types do not have. Only the
// declaration builds read this file (see `vue-declaration-options.mjs`).
import 'vue';

declare module 'vue' {
  /** New in Vue 3.5, the oldest version that the packages support. */
  export function useId(): string;
}
