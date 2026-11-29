/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See packages/pro/LICENSE.md.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// A transparency write through the automation host on two editors on two linked Y.Docs, as
// `AGENTS.md` asks: "Verify collaboration convergence when changing editing behavior". The write
// keeps the theme color (`a:schemeClr`, CT_SchemeColor, ECMA-376 Part 1, 20.1.2.3.29) and sets
// only its `a:alpha` (20.1.2.3.1, CT_PositiveFixedPercentage).

import { describe, expect, test } from 'bun:test';
import * as Y from 'yjs';
import type { AutomationOperation } from '@pptx-editor.dev/core/automation';
import {
  createBrowserAutomationHost,
  createPptxEditor,
  type PptxEditorInstance,
} from '@pptx-editor.dev/core/editor';
import {
  canonicalPackageFingerprint,
  readPptx,
  writePptx,
  xmlPartOf,
  serializeXmlPart,
} from '@pptx-editor.dev/core/store';
import { buildPptx, shape } from '../../../../scripts/fixtures/builder.ts';
import { collaborationModule, createYjsCollaborationSession } from '../index.ts';

const IN = 914_400;
const THEMED = '<a:schemeClr val="accent2"><a:lumMod val="75000"/></a:schemeClr>';
const deck = (): Uint8Array =>
  buildPptx({
    slides: [
      {
        layout: 'blank',
        shapes: shape({
          id: 2,
          name: 'T',
          x: IN,
          y: IN,
          cx: 4 * IN,
          cy: 2 * IN,
          fill: `<a:solidFill>${THEMED}</a:solidFill>`,
          line: `<a:ln w="12700"><a:solidFill>${THEMED}</a:solidFill></a:ln>`,
        }),
      },
    ],
  });

/** Two docs and a sync link that can pause, to make edits concurrent. */
function link(a: Y.Doc, b: Y.Doc) {
  const queue: [Y.Doc, Uint8Array][] = [];
  let paused = false;
  const send = (to: Y.Doc) => (update: Uint8Array, origin: unknown) => {
    if (origin === 'link') return;
    if (paused) queue.push([to, update]);
    else Y.applyUpdate(to, update, 'link');
  };
  a.on('update', send(b));
  b.on('update', send(a));
  return {
    pause: () => (paused = true),
    flush: () => {
      paused = false;
      for (const [to, update] of queue.splice(0)) Y.applyUpdate(to, update, 'link');
    },
  };
}

async function replicas() {
  const docs = [new Y.Doc(), new Y.Doc()] as const;
  docs[0].clientID = 101;
  docs[1].clientID = 202;
  const sync = link(docs[0], docs[1]);
  const editors: PptxEditorInstance[] = [];
  for (const [i, doc] of docs.entries()) {
    const session = createYjsCollaborationSession({
      doc,
      documentId: 'deck',
      identity: { actorId: `p${i}`, name: `p${i}` },
    });
    const editor = createPptxEditor({
      fixedMeasurer: true,
      substitutes: false,
      modules: [collaborationModule({ session })],
    });
    expect((await editor.load(deck())).ok).toBe(true);
    editors.push(editor);
  }
  return { a: editors[0]!, b: editors[1]!, sync };
}

/** Send automation writes to shape 2 of slide 1. */
function write(editor: PptxEditorInstance, ...writes: AutomationOperation[]): void {
  const operations: AutomationOperation[] = [
    { op: 'getSlide', key: { index: 0 } },
    { op: 'getShape', container: { result: 0 }, key: { id: '2' } },
    ...writes,
  ];
  const response = createBrowserAutomationHost(editor).execute({ operations });
  if (!response.ok) throw new Error(JSON.stringify(response.results));
}

const fillTo = (transparency: number): AutomationOperation => ({
  op: 'setFill',
  shape: { result: 1 },
  fill: { kind: 'transparency', transparency },
});
const lineTo = (transparency: number): AutomationOperation => ({
  op: 'setLine',
  shape: { result: 1 },
  line: { transparency },
});

const fingerprint = (e: PptxEditorInstance) =>
  canonicalPackageFingerprint(e.session!.store.package);

/** Both replicas match, live and after save and reopen. */
function converged(a: PptxEditorInstance, b: PptxEditorInstance): void {
  expect(fingerprint(a)).toBe(fingerprint(b));
  const saved = (e: PptxEditorInstance) => {
    const reopened = readPptx(writePptx(e.session!.store.package));
    if (!reopened.ok) throw new Error('reopen failed');
    return canonicalPackageFingerprint(reopened.pkg);
  };
  expect(saved(a)).toBe(saved(b));
}

const slideXml = (e: PptxEditorInstance): string =>
  serializeXmlPart(xmlPartOf(e.session!.store.package, e.session!.info.slides[0].partName)!);

describe('fill and line transparency through automation under collaboration', () => {
  test('a write on one peer reaches the other with the theme color kept', async () => {
    const { a, b } = await replicas();
    write(a, fillTo(0.4), lineTo(0.2));
    converged(a, b);
    const xml = slideXml(b);
    expect(xml).toContain('<a:lumMod val="75000"/><a:alpha val="60000"/></a:schemeClr>');
    expect(xml).toContain('<a:lumMod val="75000"/><a:alpha val="80000"/></a:schemeClr>');
    expect(xml).not.toContain('srgbClr');
  });

  /** The fill transparency that the automation host reads on a peer. */
  function readTransparency(editor: PptxEditorInstance): unknown {
    const response = createBrowserAutomationHost(editor).execute({
      operations: [
        { op: 'getSlide', key: { index: 0 } },
        { op: 'getShape', container: { result: 0 }, key: { id: '2' } },
        { op: 'readFill', shape: { result: 1 } },
      ],
    });
    const last = response.results[2];
    return last?.status === 'ok' && last.value.kind === 'fill'
      ? last.value.fill.transparency
      : null;
  }

  test('concurrent writes on an existing alpha converge to one a:alpha per color', async () => {
    const { a, b, sync } = await replicas();
    write(a, fillTo(0.1), lineTo(0.1));
    sync.pause();
    write(a, fillTo(0.3), lineTo(0.3));
    write(b, fillTo(0.7), lineTo(0.7));
    sync.flush();
    converged(a, b);
    const xml = slideXml(a);
    expect(xml).not.toContain('srgbClr');
    for (const color of xml.match(/<a:schemeClr val="accent2">.*?<\/a:schemeClr>/g) ?? [])
      expect((color.match(/<a:alpha /g) ?? []).length).toBe(1);
    expect(readTransparency(a)).toBe(readTransparency(b));
  });

  test('concurrent first writes converge, keep the theme color, and read the same on both peers', async () => {
    // Each peer inserts an `a:alpha`. EG_ColorTransform is an unbounded choice, so the merged
    // color with two is valid; both peers hold the same XML and read the same value. The
    // next write replaces both with one.
    const { a, b, sync } = await replicas();
    sync.pause();
    write(a, fillTo(0.3));
    write(b, fillTo(0.7));
    sync.flush();
    converged(a, b);
    expect(slideXml(a)).not.toContain('srgbClr');
    expect([0.3, 0.7]).toContain(readTransparency(a) as number);
    expect(readTransparency(a)).toBe(readTransparency(b));
    write(b, fillTo(0.5));
    converged(a, b);
    const fill = /<p:spPr>.*?<a:solidFill>(.*?)<\/a:solidFill>/.exec(slideXml(a))?.[1];
    expect(fill).toBe(
      '<a:schemeClr val="accent2"><a:lumMod val="75000"/><a:alpha val="50000"/></a:schemeClr>'
    );
  });
});
