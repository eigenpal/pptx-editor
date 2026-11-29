import { afterAll, describe, expect, test } from 'bun:test';
import { GlobalWindow } from 'happy-dom';
import * as Y from 'yjs';
import { createPptxEditor, type PptxEditorInstance } from '@pptx-editor.dev/core/editor';
import { canonicalPackageFingerprint } from '@pptx-editor.dev/core/store';
import { buildPptx, shape, solid } from '../../../../scripts/fixtures/builder.ts';
import { collaborationModule, createYjsCollaborationSession } from '../index.ts';
import { joinedWrites, type AttributeWrite } from '../collaboration/yjs/undo-repair.ts';

// A pointer drag of a shape on one of two editors on linked Y.Docs: the peer gets nothing while
// the pointer moves, one update set on release, and both replicas converge. One undo on the
// dragging peer reverts the whole drag on both.

const IN = 914_400;
const deck = (): Uint8Array =>
  buildPptx({
    slides: [
      {
        layout: 'blank',
        shapes:
          shape({
            id: 2,
            name: 'A',
            x: IN,
            y: IN,
            cx: 2 * IN,
            cy: IN,
            fill: solid('4472C4'),
          }) +
          shape({
            id: 3,
            name: 'B',
            x: 6 * IN,
            y: 4 * IN,
            cx: IN,
            cy: IN,
            fill: solid('ED7D31'),
            // An arrow: its adjust handles drag (`setAdjustments`).
            prst: 'rightArrow',
          }),
      },
    ],
  });

// A DOM for this file only: the test run registers no global DOM.
const win = new GlobalWindow();
const doc = win.document as unknown as Document;
afterAll(() => win.happyDOM.close());
const frame = (): Promise<void> => new Promise((r) => setTimeout(r, 40));

async function replica(ydoc: Y.Doc, actorId: string) {
  const session = createYjsCollaborationSession({
    doc: ydoc,
    documentId: 'deck',
    identity: { actorId, name: actorId },
  });
  const editor = createPptxEditor({
    fixedMeasurer: true,
    substitutes: false,
    modules: [collaborationModule({ session })],
  });
  expect((await editor.load(deck())).ok).toBe(true);
  return editor;
}

const fingerprint = (e: PptxEditorInstance) =>
  canonicalPackageFingerprint(e.session!.store.package);
const xfrmOf = (e: PptxEditorInstance) => e.session!.layout(0)!.items[0]!.element.xfrm;

/** Two linked editors; A is attached to a surface that pointer events drive. */
async function room() {
  const g = globalThis as { ResizeObserver?: unknown };
  const had = 'ResizeObserver' in g;
  g.ResizeObserver ??= (win as unknown as { ResizeObserver: unknown }).ResizeObserver;
  const docA = new Y.Doc();
  const docB = new Y.Doc();
  const sent = { count: 0 };
  docA.on('update', (u: Uint8Array, origin: unknown) => {
    if (origin === 'link') return;
    sent.count += 1;
    Y.applyUpdate(docB, u, 'link');
  });
  docB.on('update', (u: Uint8Array, origin: unknown) => {
    if (origin !== 'link') Y.applyUpdate(docA, u, 'link');
  });
  const a = await replica(docA, 'a');
  const b = await replica(docB, 'b');
  expect(fingerprint(a)).toBe(fingerprint(b));
  const host = doc.createElement('div') as unknown as HTMLElement;
  doc.body.append(host as unknown as Node);
  a.attach(host);
  a.setZoom(1);
  const stage = host.querySelector('.pptx-surface__stage') as HTMLElement;
  stage.getBoundingClientRect = () =>
    ({ left: 0, top: 0, right: 1280, bottom: 720, width: 1280, height: 720 }) as DOMRect;
  const width = a.session!.layout(0)!.slide.width;
  const pointer = (type: string, target: EventTarget, x: number, y: number) =>
    target.dispatchEvent(
      new win.MouseEvent(type, {
        clientX: (x / width) * 1280,
        clientY: (y / width) * 1280,
        button: 0,
        bubbles: true,
        cancelable: true,
      }) as unknown as Event
    );
  const done = () => {
    a.destroy();
    b.destroy();
    host.remove();
    if (!had) delete g.ResizeObserver;
  };
  /** Press on shape A and move it by 1.5 in and 0.75 in, in six steps. */
  const dragA = () => {
    pointer('pointerdown', stage, 2 * IN, 1.5 * IN);
    sent.count = 0;
    for (let i = 1; i <= 6; i += 1)
      pointer('pointermove', doc, 2 * IN + i * 0.25 * IN, 1.5 * IN + i * 0.125 * IN);
  };
  const release = () => pointer('pointerup', doc, 3.5 * IN, 2.25 * IN);
  return { a, b, host, sent, dragA, release, done, pointer, stage };
}

const preview = (host: HTMLElement) => host.querySelector('[data-kind="drag-preview"]');

describe('a shape drag in a collaboration room', () => {
  test('sends one update set on release, converges, and undoes in one step', async () => {
    const { a, b, sent, dragA, release, done } = await room();
    dragA();
    expect(sent.count).toBe(0);
    expect(xfrmOf(b)).toMatchObject({ x: IN, y: IN });
    release();
    expect(sent.count).toBeGreaterThan(0);
    expect(xfrmOf(a)).toMatchObject({ x: 2.5 * IN, y: 1.75 * IN });
    expect(xfrmOf(b)).toMatchObject({ x: 2.5 * IN, y: 1.75 * IN });
    expect(fingerprint(a)).toBe(fingerprint(b));

    a.exec({ type: 'undo' });
    expect(xfrmOf(a)).toMatchObject({ x: IN, y: IN });
    expect(xfrmOf(b)).toMatchObject({ x: IN, y: IN });
    expect(fingerprint(a)).toBe(fingerprint(b));
    done();
  });

  test('a peer edit to another shape repaints the slide and keeps the drag', async () => {
    const { a, b, host, dragA, release, done } = await room();
    dragA();
    // Node ids are each peer's own: A paints `host`, B edits.
    const shownB = a.session!.layout(0)!.items[1]!.element.nodeId;
    const paintedB = () => host.querySelector(`.pptx-surface__slide [data-node-id="${shownB}"]`);
    const before = paintedB();
    expect(before).not.toBeNull();
    // The peer fills shape B green.
    b.setSelection({ kind: 'shapes', nodeIds: [b.session!.layout(0)!.items[1]!.element.nodeId] });
    expect(b.exec({ type: 'setShapeFill', color: '#70AD47' }).ok).toBe(true);
    // Shape B paints again; the slide keeps the nodes of the shapes that did not change.
    expect(paintedB()).not.toBe(before);
    expect(preview(host)).not.toBeNull();
    release();
    // Both edits stay: the move and the peer's fill.
    expect(xfrmOf(a)).toMatchObject({ x: 2.5 * IN, y: 1.75 * IN });
    expect(xfrmOf(b)).toMatchObject({ x: 2.5 * IN, y: 1.75 * IN });
    expect(fingerprint(a)).toBe(fingerprint(b));
    expect(host.querySelector('.pptx-surface__slide')?.innerHTML.toLowerCase()).toContain('70ad47');
    done();
  });

  test('a peer edit to the dragged shape cancels the drag', async () => {
    const { a, b, host, sent, dragA, release, done } = await room();
    dragA();
    // The peer fills the dragged shape green.
    b.setSelection({ kind: 'shapes', nodeIds: [b.session!.layout(0)!.items[0]!.element.nodeId] });
    expect(b.exec({ type: 'setShapeFill', color: '#70AD47' }).ok).toBe(true);
    expect(preview(host)).toBeNull();
    // The region is cleared, then says the cancel on the next frame.
    await frame();
    expect(host.querySelector('[aria-live]')?.textContent).toBe('canvas.dragCanceled');
    sent.count = 0;
    release();
    // The release writes nothing: the shape keeps its place and the peer's fill.
    expect(sent.count).toBe(0);
    expect(xfrmOf(a)).toMatchObject({ x: IN, y: IN });
    expect(fingerprint(a)).toBe(fingerprint(b));
    expect(host.querySelector('.pptx-surface__slide')?.innerHTML.toLowerCase()).toContain('70ad47');
    done();
  });

  test('a peer delete during the drag leaves no preview and writes nothing on release', async () => {
    const { a, b, host, dragA, release, done } = await room();
    dragA();
    b.setSelection({ kind: 'shapes', nodeIds: [b.session!.layout(0)!.items[0]!.element.nodeId] });
    expect(b.exec({ type: 'delete' }).ok).toBe(true);
    expect(a.session!.layout(0)!.items).toHaveLength(1);
    expect(preview(host)).toBeNull();
    release();
    expect(preview(host)).toBeNull();
    expect(a.snapshot().lastRejection ?? null).toBeNull();
    expect(a.session!.layout(0)!.items).toHaveLength(1);
    expect(fingerprint(a)).toBe(fingerprint(b));
    done();
  });
});

describe('the turn of a multiple selection in a collaboration room', () => {
  test('sends one update set on release, converges, and undoes both shapes in one step', async () => {
    const { a, b, host, sent, pointer, done } = await room();
    const ids = a.session!.layout(0)!.items.map((i) => i.element.nodeId);
    a.setSelection({ kind: 'shapes', nodeIds: ids });
    const h = host.querySelector('[data-handle="rot"]')!;
    expect(h).not.toBeNull();
    const start = { x: Number(h.getAttribute('cx')), y: Number(h.getAttribute('cy')) };
    // A and B cover 1 to 7 inches across and 1 to 5 down: the center is (4 in, 3 in).
    const r = 3 * IN - start.y;
    pointer('pointerdown', h, start.x, start.y);
    sent.count = 0;
    for (let i = 1; i <= 6; i += 1) {
      const t = (i / 6) * (Math.PI / 2);
      pointer('pointermove', doc, 4 * IN + r * Math.sin(t), 3 * IN - r * Math.cos(t));
    }
    expect(sent.count).toBe(0);
    pointer('pointerup', doc, 4 * IN + r, 3 * IN);
    expect(sent.count).toBeGreaterThan(0);
    const rots = (e: PptxEditorInstance) =>
      e.session!.layout(0)!.items.map((i) => Math.round(i.element.xfrm.rot * 1000) / 1000);
    expect(rots(a)).toEqual([90, 90]);
    expect(rots(b)).toEqual([90, 90]);
    expect(fingerprint(a)).toBe(fingerprint(b));

    a.exec({ type: 'undo' });
    expect(rots(a)).toEqual([0, 0]);
    expect(rots(b)).toEqual([0, 0]);
    expect(xfrmOf(b)).toMatchObject({ x: IN, y: IN });
    expect(fingerprint(a)).toBe(fingerprint(b));
    done();
  });

  test('a resize released where it started sends nothing and leaves no undo step', async () => {
    const { a, b, host, sent, pointer, done } = await room();
    const id = a.session!.layout(0)!.items[0]!.element.nodeId;
    a.setSelection({ kind: 'shapes', nodeIds: [id] });
    const h = host.querySelector('[data-handle="se"]')!;
    pointer('pointerdown', h, 3 * IN, 2 * IN);
    sent.count = 0;
    pointer('pointermove', doc, 4 * IN, 3 * IN);
    pointer('pointermove', doc, 3 * IN, 2 * IN);
    pointer('pointerup', doc, 3 * IN, 2 * IN);
    expect(sent.count).toBe(0);
    expect(a.snapshot().canUndo).toBe(false);
    expect(fingerprint(a)).toBe(fingerprint(b));
    done();
  });

  test('an adjust drag back where it started converges and leaves no undo step', async () => {
    const { a, b, host, dragA, release, done } = await room();
    // An adjust drag reads the held button: a move with none ends it.
    const width = a.session!.layout(0)!.slide.width;
    const pointer = (type: string, target: EventTarget, x: number, y: number) =>
      target.dispatchEvent(
        new win.MouseEvent(type, {
          clientX: (x / width) * 1280,
          clientY: (y / width) * 1280,
          button: 0,
          buttons: type === 'pointerup' ? 0 : 1,
          bubbles: true,
          cancelable: true,
        }) as unknown as Event
      );
    // A real edit first: the undo after the adjust drag must revert it.
    dragA();
    release();
    const arrow = a.session!.layout(0)!.items[1]!;
    a.setSelection({ kind: 'shapes', nodeIds: [arrow.element.nodeId] });
    const before = fingerprint(a);
    const d = host.querySelector('[data-adjust-handle="1"]')!;
    const drawn = d.getAttribute('d');
    // The diamond's path starts 5 px above its center.
    const [, x, y] = /^M(\S+) (\S+)L/.exec(d.getAttribute('d')!)!.map(Number);
    const at = { x: x!, y: y! + 5 * 9525 };
    pointer('pointerdown', d, at.x, at.y);
    pointer('pointermove', doc, at.x - 0.4 * IN, at.y);
    expect(fingerprint(b)).not.toBe(before);
    pointer('pointermove', doc, at.x, at.y);
    pointer('pointerup', doc, at.x, at.y);
    // The deck is as it was on both replicas, and the head handle is back at the press.
    expect(host.querySelector('[data-adjust-handle="1"]')!.getAttribute('d')).toBe(drawn);
    expect(fingerprint(a)).toBe(before);
    expect(fingerprint(b)).toBe(before);
    // The next undo reverts the move of A: the adjust drag left no step.
    expect(a.exec({ type: 'undo' }).ok).toBe(true);
    expect(xfrmOf(a)).toMatchObject({ x: IN, y: IN });
    expect(xfrmOf(b)).toMatchObject({ x: IN, y: IN });
    expect(a.snapshot().canUndo).toBe(false);
    expect(fingerprint(a)).toBe(fingerprint(b));
    done();
  });

  test('steps of one gesture that net to zero leave no undo step in the room', async () => {
    // Nudges of one selection are one gesture, as the steps of a table grid line drag are.
    const { a, b, dragA, release, done } = await room();
    dragA();
    release();
    const id = a.session!.layout(0)!.items[0]!.element.nodeId;
    a.setSelection({ kind: 'shapes', nodeIds: [id] });
    const at = { ...xfrmOf(a) };
    expect(a.exec({ type: 'nudge', dx: 9525, dy: 0 }).ok).toBe(true);
    expect(a.exec({ type: 'nudge', dx: 0, dy: 9525 }).ok).toBe(true);
    expect(a.exec({ type: 'nudge', dx: -9525, dy: -9525 }).ok).toBe(true);
    expect(xfrmOf(a)).toMatchObject({ x: at.x, y: at.y });
    expect(xfrmOf(b)).toMatchObject({ x: at.x, y: at.y });
    // The next undo reverts the drag: the nudges left no step.
    expect(a.exec({ type: 'undo' }).ok).toBe(true);
    expect(xfrmOf(a)).toMatchObject({ x: IN, y: IN });
    expect(xfrmOf(b)).toMatchObject({ x: IN, y: IN });
    expect(a.snapshot().canUndo).toBe(false);
    expect(fingerprint(a)).toBe(fingerprint(b));
    // Redo puts the drag back, where the nudges left the shape.
    expect(a.exec({ type: 'redo' }).ok).toBe(true);
    expect(xfrmOf(a)).toMatchObject({ x: at.x, y: at.y });
    expect(xfrmOf(b)).toMatchObject({ x: at.x, y: at.y });
    expect(fingerprint(a)).toBe(fingerprint(b));
    done();
  });
});

describe('joinedWrites', () => {
  test('keeps the value before the first step and the value after the second, per key', () => {
    const map = new Y.Doc().getMap('attrs') as Y.Map<unknown>;
    const first: AttributeWrite[] = [[map, 'x', '0', '5']];
    const then: AttributeWrite[] = [
      [map, 'x', '5', '5'],
      [map, 'y', '1', '1'],
    ];
    expect(joinedWrites(first, then)).toEqual([
      [map, 'x', '0', '5'],
      [map, 'y', '1', '1'],
    ]);
    // The first step's list stays as it was.
    expect(first).toEqual([[map, 'x', '0', '5']]);
  });
});
