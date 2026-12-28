// The notes find match is a CSS custom highlight. Its rule comes from the painter and not from
// `editor.css`, because older Turbopack versions reject a stylesheet that holds `::highlight()`.

import { afterEach, beforeEach, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { GlobalWindow } from 'happy-dom';
import { buildPptx } from '../../../../../scripts/fixtures/builder.ts';
import {
  clearNotesFindMatch,
  createPptxEditor,
  NOTES_FIND_HIGHLIGHT,
  paintNotesFindMatch,
} from '../index.ts';
import { renderNotes } from '../notes-dom.ts';

// A DOM of this file's own: the core run has no global DOM (`bun run test`).
const document = new GlobalWindow().document as unknown as Document;

// happy-dom cannot parse a `::highlight()` rule, so the tests read the text of each sheet.
const text = new WeakMap<CSSStyleSheet, string>();
document.defaultView!.CSSStyleSheet.prototype.replaceSync = function (css) {
  text.set(this, css);
};

const global = globalThis as { CSS?: unknown; Highlight?: unknown };
const saved = { CSS: global.CSS, Highlight: global.Highlight };
let painted: Map<string, { ranges: Range[] }>;
beforeEach(() => {
  painted = new Map();
  global.CSS = { highlights: painted };
  global.Highlight = class {
    readonly ranges: Range[] = [];
    add(range: Range): void {
      this.ranges.push(range);
    }
  };
});
afterEach(() => {
  Object.assign(global, saved);
  document.adoptedStyleSheets = [];
  document.body.replaceChildren();
});

/** An editor whose find shows the notes match, and a notes field in `parent` that shows it. */
async function matchIn(parent: ParentNode & Node) {
  const editor = createPptxEditor({ fixedMeasurer: true, substitutes: false });
  await editor.load(buildPptx({ slides: [{ shapes: '', notes: 'say alpha here' }] }));
  editor.find.next('alpha');
  const paragraphs = editor.snapshot().notesFormatted ?? [];
  const field = document.createElement('div');
  field.className = 'pptx-notes__text';
  renderNotes(field, paragraphs);
  parent.append(field);
  return { field, paint: () => paintNotesFindMatch(editor, field, paragraphs) };
}

const rules = (scope: DocumentOrShadowRoot) =>
  scope.adoptedStyleSheets.flatMap((sheet) => text.get(sheet) ?? []);

test('the editor stylesheet holds no ::highlight() rule', () => {
  const css = readFileSync(new URL('../../styles/editor.css', import.meta.url), 'utf8');
  expect(css).not.toContain('::highlight(');
});

test('a painted match gives the document one highlight rule, next to the sheets of the host', async () => {
  const host = new document.defaultView!.CSSStyleSheet();
  document.adoptedStyleSheets = [host];
  const { field, paint } = await matchIn(document.body);
  expect(rules(document)).toEqual([]);

  expect(paint()).toBe(true);
  expect(painted.get(NOTES_FIND_HIGHLIGHT)?.ranges.map(String)).toEqual(['alpha']);
  expect(document.adoptedStyleSheets[0]).toBe(host);
  expect(rules(document)).toHaveLength(1);
  expect(rules(document)[0]).toContain(`::highlight(${NOTES_FIND_HIGHLIGHT})`);

  paint();
  expect(rules(document)).toHaveLength(1);
  // A host that replaces the list gets the rule again with the next match.
  document.adoptedStyleSheets = [];
  paint();
  expect(rules(document)).toHaveLength(1);

  clearNotesFindMatch(field);
  expect(painted.has(NOTES_FIND_HIGHLIGHT)).toBe(false);
});

test('a notes field in a shadow root gets the rule in that root', async () => {
  const host = document.createElement('div');
  document.body.append(host);
  const root = host.attachShadow({ mode: 'open' });
  const { field, paint } = await matchIn(root);
  expect(paint()).toBe(true);
  expect(rules(root)).toHaveLength(1);
  expect(rules(document)).toEqual([]);
  clearNotesFindMatch(field);
});
