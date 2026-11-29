// Connector ends glue to the connection sites of shapes (`a:stCxn`, `a:endCxn`), and glued
// connectors follow the shapes they glue to. Straight, elbow, and curved connectors alike.

import { describe, expect, test } from 'bun:test';
import { buildPptx, shape } from '../../../../../scripts/fixtures/builder.ts';
import { presetConnectionSites } from '@eigenpal/ooxml-core';
import { apply, type LayoutItem } from '../../layout/index.ts';
import { serializeXmlPart, xmlPartOf } from '../../store/index.ts';
import { findItem, lineEnds } from '../../automation/commands/placement.ts';
import { elbowCorners, elbowPoints, placedSites } from '../../automation/commands/connectors.ts';
import { createPptxEditor, type PptxEditorInstance } from '../index.ts';
import { dragStep, startDrag } from '../surface-drag.ts';
import { preview } from '../drag-preview.ts';
import { handleElements } from '../surface-handles.ts';

const IN = 914_400;

/** A connector (`p:cxnSp`) with a preset, optionally glued (`a:stCxn`, `a:endCxn`). */
function connector(o: {
  id: number;
  prst: string;
  x: number;
  y: number;
  cx: number;
  cy: number;
  st?: [number, number];
  end?: [number, number];
}): string {
  const glue =
    (o.st ? `<a:stCxn id="${o.st[0]}" idx="${o.st[1]}"/>` : '') +
    (o.end ? `<a:endCxn id="${o.end[0]}" idx="${o.end[1]}"/>` : '');
  return (
    `<p:cxnSp><p:nvCxnSpPr><p:cNvPr id="${o.id}" name="C${o.id}"/><p:cNvCxnSpPr>${glue}</p:cNvCxnSpPr><p:nvPr/></p:nvCxnSpPr>` +
    `<p:spPr><a:xfrm><a:off x="${o.x}" y="${o.y}"/><a:ext cx="${o.cx}" cy="${o.cy}"/></a:xfrm>` +
    `<a:prstGeom prst="${o.prst}"><a:avLst/></a:prstGeom><a:ln w="19050"><a:solidFill><a:srgbClr val="000000"/></a:solidFill></a:ln></p:spPr></p:cxnSp>`
  );
}

/**
 * Two boxes: A at (1 in, 2 in) and B at (6 in, 3 in), each 2 in × 1 in. A rect's sites are
 * top (0), left (1), bottom (2), right (3).
 */
function deck(connectors: string): Uint8Array {
  return buildPptx({
    slides: [
      {
        layout: 'blank',
        shapes:
          shape({ id: 2, name: 'A', x: IN, y: 2 * IN, cx: 2 * IN, cy: IN }) +
          shape({ id: 3, name: 'B', x: 6 * IN, y: 3 * IN, cx: 2 * IN, cy: IN }) +
          connectors,
      },
    ],
  });
}

async function open(bytes: Uint8Array): Promise<PptxEditorInstance> {
  const e = createPptxEditor({ fixedMeasurer: true, substitutes: false });
  expect((await e.load(bytes)).ok).toBe(true);
  return e;
}

const items = (e: PptxEditorInstance): readonly LayoutItem[] => e.session!.layout(0)!.items;
const named = (e: PptxEditorInstance, name: string): LayoutItem =>
  items(e).find((i) => i.element.name === name)!;
const slideXml = (e: PptxEditorInstance): string =>
  serializeXmlPart(xmlPartOf(e.session!.store.package, e.session!.info.slides[0].partName)!);
const near = (a: { x: number; y: number }, b: { x: number; y: number }, tol = 50): boolean =>
  Math.abs(a.x - b.x) <= tol && Math.abs(a.y - b.y) <= tol;
const endsOf = (e: PptxEditorInstance, name: string) => lineEnds(named(e, name))!;
/** The corners of a connector's path on the slide, in inches, rounded to 0.01 in. */
const cornersOf = (e: PptxEditorInstance, name: string): number[][] => {
  const item = named(e, name);
  if (item.kind !== 'shape') return [];
  return item.geometry.paths[0].commands
    .filter((c) => c.op === 'M' || c.op === 'L')
    .map((c) => apply(item.matrix, (c as { x: number }).x, (c as { y: number }).y))
    .map((p) => [Math.round((p.x / IN) * 100) / 100, Math.round((p.y / IN) * 100) / 100]);
};
const presetOf = (e: PptxEditorInstance, name: string): string => {
  const g = (named(e, name).element as { geometry: { kind: string; preset?: string } }).geometry;
  return g.kind === 'preset' ? g.preset! : g.kind;
};

/** Drag one end of connector `name` to slide point `to` and release: one `setTransforms`. */
function dragEnd(
  e: PptxEditorInstance,
  name: string,
  which: 'start' | 'end',
  to: { x: number; y: number }
): ReturnType<typeof dragStep> {
  const item = named(e, name);
  const from = lineEnds(item)![which];
  const d = startDrag(e.session!.layout(0), which, [item.element.nodeId], from, 'g')!;
  const step = dragStep(d, to, {
    shift: false,
    snapTo: null,
    glueTo: 0.1 * IN,
    aspectLocked: () => false,
  });
  expect(e.exec({ type: 'setTransforms', items: step.items }).ok).toBe(true);
  return step;
}

describe('connection sites', () => {
  test('a preset lists its a:cxnLst sites with their angles', () => {
    const sites = presetConnectionSites('rect', 200, 100, new Map());
    expect(sites).toEqual([
      { x: 100, y: 0, angle: 270 },
      { x: 0, y: 50, angle: 180 },
      { x: 100, y: 100, angle: 90 },
      { x: 200, y: 50, angle: 0 },
    ]);
  });

  test('sites are placed on the slide with the shape transform', async () => {
    const e = await open(deck(''));
    const right = placedSites(named(e, 'A'))[3];
    expect(near(right, { x: 3 * IN, y: 2.5 * IN }, 1)).toBe(true);
    expect([right.dx, right.dy]).toEqual([1, 0]);
  });
});

describe('elbow routes', () => {
  const s = { x: 0, y: 0 };
  test('facing sites turn half way (three segments)', () => {
    const pts = elbowPoints(s, { x: 1, y: 0 }, { x: 1000, y: 500 }, { x: -1, y: 0 }, 100);
    expect(pts).toEqual([s, { x: 500, y: 0 }, { x: 500, y: 500 }, { x: 1000, y: 500 }]);
  });
  test('perpendicular sites turn once (two segments)', () => {
    const pts = elbowPoints(s, { x: 1, y: 0 }, { x: 1000, y: 500 }, { x: 0, y: -1 }, 100);
    expect(pts).toEqual([s, { x: 1000, y: 0 }, { x: 1000, y: 500 }]);
  });
  test('sites that face the same way go around both ends', () => {
    const pts = elbowPoints(s, { x: 0, y: -1 }, { x: 1000, y: 200 }, { x: 0, y: -1 }, 100);
    expect(pts).toEqual([s, { x: 0, y: -100 }, { x: 1000, y: -100 }, { x: 1000, y: 200 }]);
  });
  test('back to back sites run out of both and cross between them (five segments)', () => {
    const pts = elbowPoints(s, { x: 1, y: 0 }, { x: -1000, y: 600 }, { x: -1, y: 0 }, 100);
    expect(pts.length).toBe(6);
  });
});

describe('gluing a connector end', () => {
  for (const prst of ['straightConnector1', 'bentConnector3', 'curvedConnector3']) {
    test(`a ${prst} end dragged near a site glues to it`, async () => {
      const e = await open(
        deck(connector({ id: 4, prst, x: 3.5 * IN, y: 5 * IN, cx: 2 * IN, cy: IN }))
      );
      // A's right site is at (3 in, 2.5 in); B's left site at (6 in, 3.5 in).
      const step = dragEnd(e, 'C4', 'start', { x: 3.05 * IN, y: 2.52 * IN });
      expect(step.guides.some((g) => g.kind === 'site' && g.glued)).toBe(true);
      dragEnd(e, 'C4', 'end', { x: 5.96 * IN, y: 3.47 * IN });
      const xml = slideXml(e);
      expect(xml).toContain('<a:stCxn id="2" idx="3"/>');
      expect(xml).toContain('<a:endCxn id="3" idx="1"/>');
      const ends = endsOf(e, 'C4');
      expect(near(ends.start, { x: 3 * IN, y: 2.5 * IN })).toBe(true);
      expect(near(ends.end, { x: 6 * IN, y: 3.5 * IN })).toBe(true);
      // An elbow from a right site to a left site turns half way.
      if (prst !== 'straightConnector1') expect(presetOf(e, 'C4')).toBe(prst);
    });
  }

  test('an end released where it started writes nothing and leaves no undo step', async () => {
    const free = connector({
      id: 4,
      prst: 'straightConnector1',
      x: 3 * IN,
      y: 5 * IN,
      cx: 2 * IN,
      cy: IN,
    });
    const glued = connector({
      id: 5,
      prst: 'bentConnector3',
      x: 3 * IN,
      y: 2.5 * IN,
      cx: 3 * IN,
      cy: IN,
      st: [2, 3],
      end: [3, 1],
    });
    const e = await open(deck(free + glued));
    const xml = slideXml(e);
    let changes = 0;
    e.session!.store.subscribe(() => void (changes += 1));
    // A free end back on its own point, and a glued end back on its own site.
    for (const [name, which] of [
      ['C4', 'end'],
      ['C4', 'start'],
      ['C5', 'end'],
      ['C5', 'start'],
    ] as const)
      dragEnd(e, name, which, endsOf(e, name)[which]);
    expect(slideXml(e)).toBe(xml);
    expect(changes).toBe(0);
    expect(e.snapshot().canUndo).toBe(false);
  });

  test('an end dragged away from every site lets go', async () => {
    const e = await open(
      deck(
        connector({
          id: 4,
          prst: 'bentConnector3',
          x: 3 * IN,
          y: 2.5 * IN,
          cx: 3 * IN,
          cy: IN,
          st: [2, 3],
          end: [3, 1],
        })
      )
    );
    dragEnd(e, 'C4', 'end', { x: 9 * IN, y: 6 * IN });
    const xml = slideXml(e);
    expect(xml).toContain('<a:stCxn id="2" idx="3"/>');
    expect(xml).not.toContain('endCxn');
  });

  test('an elbow glued to a top site leaves upward and picks its preset', async () => {
    const e = await open(
      deck(connector({ id: 4, prst: 'bentConnector3', x: 3.5 * IN, y: 5 * IN, cx: 2 * IN, cy: IN }))
    );
    dragEnd(e, 'C4', 'start', { x: 3 * IN, y: 2.5 * IN });
    // B's top site (7 in, 3 in): right out of A, then down into B's top.
    dragEnd(e, 'C4', 'end', { x: 7 * IN, y: 3 * IN });
    expect(slideXml(e)).toContain('<a:endCxn id="3" idx="0"/>');
    expect(presetOf(e, 'C4')).toBe('bentConnector2');
    expect(cornersOf(e, 'C4')).toEqual([
      [3, 2.5],
      [7, 2.5],
      [7, 3],
    ]);
    const ends = endsOf(e, 'C4');
    expect(near(ends.start, { x: 3 * IN, y: 2.5 * IN })).toBe(true);
    expect(near(ends.end, { x: 7 * IN, y: 3 * IN })).toBe(true);
  });
});

describe('elbow connectors route from site to site', () => {
  test('facing sites: the route turns half way', async () => {
    const e = await open(
      deck(
        connector({
          id: 4,
          prst: 'bentConnector3',
          x: 0,
          y: 0,
          cx: IN,
          cy: IN,
          st: [2, 3],
          end: [3, 1],
        })
      )
    );
    const a = named(e, 'A');
    // Any move of A routes the connector again.
    const x = a.element.xfrm;
    const same = { nodeId: a.element.nodeId, x: x.x, y: x.y + 1, cx: x.cx, cy: x.cy, rot: 0 };
    expect(e.exec({ type: 'setTransforms', items: [same] }).ok).toBe(true);
    expect(cornersOf(e, 'C4')).toEqual([
      [3, 2.5],
      [4.5, 2.5],
      [4.5, 3.5],
      [6, 3.5],
    ]);
  });

  test('a bottom site leaves downward: the box turns 90°', async () => {
    const e = await open(
      deck(
        connector({
          id: 4,
          prst: 'bentConnector3',
          x: 0,
          y: 0,
          cx: IN,
          cy: IN,
          st: [2, 2],
          end: [3, 1],
        })
      )
    );
    const a = named(e, 'A');
    const x = a.element.xfrm;
    const same = { nodeId: a.element.nodeId, x: x.x, y: x.y + 1, cx: x.cx, cy: x.cy, rot: 0 };
    expect(e.exec({ type: 'setTransforms', items: [same] }).ok).toBe(true);
    expect(presetOf(e, 'C4')).toBe('bentConnector2');
    expect(cornersOf(e, 'C4')).toEqual([
      [2, 3],
      [2, 3.5],
      [6, 3.5],
    ]);
    expect(slideXml(e)).toContain('rot="5400000"');
  });

  test('a curve routes as an elbow does, with the curved preset', async () => {
    const e = await open(
      deck(
        connector({
          id: 4,
          prst: 'curvedConnector3',
          x: 0,
          y: 0,
          cx: IN,
          cy: IN,
          st: [2, 0],
          end: [3, 0],
        })
      )
    );
    const a = named(e, 'A');
    const x = a.element.xfrm;
    const same = { nodeId: a.element.nodeId, x: x.x, y: x.y + 1, cx: x.cx, cy: x.cy, rot: 0 };
    expect(e.exec({ type: 'setTransforms', items: [same] }).ok).toBe(true);
    // Both top sites face up: around both ends, three segments.
    expect(presetOf(e, 'C4')).toBe('curvedConnector3');
    const ends = endsOf(e, 'C4');
    expect(near(ends.start, { x: 2 * IN, y: 2 * IN })).toBe(true);
    expect(near(ends.end, { x: 7 * IN, y: 3 * IN })).toBe(true);
  });
});

describe('glued connectors follow their shapes', () => {
  const glued = (prst: string): string =>
    connector({ id: 4, prst, x: 3 * IN, y: 2.5 * IN, cx: 3 * IN, cy: IN, st: [2, 3], end: [3, 1] });

  for (const prst of ['straightConnector1', 'bentConnector3', 'curvedConnector3']) {
    test(`a ${prst} reroutes when a glued shape moves`, async () => {
      const e = await open(deck(glued(prst)));
      const b = named(e, 'B');
      const x = b.element.xfrm;
      // B moves down 2 in and right 1 in.
      const moved = {
        nodeId: b.element.nodeId,
        x: x.x + IN,
        y: x.y + 2 * IN,
        cx: x.cx,
        cy: x.cy,
        rot: 0,
      };
      expect(e.exec({ type: 'setTransforms', items: [moved] }).ok).toBe(true);
      const ends = endsOf(e, 'C4');
      expect(near(ends.start, { x: 3 * IN, y: 2.5 * IN })).toBe(true);
      expect(near(ends.end, { x: 7 * IN, y: 5.5 * IN })).toBe(true);
      // The glue stays, and one undo puts the shape and the connector back.
      expect(slideXml(e)).toContain('<a:endCxn id="3" idx="1"/>');
      e.exec({ type: 'undo' });
      expect(near(endsOf(e, 'C4').end, { x: 6 * IN, y: 3.5 * IN })).toBe(true);
    });
  }

  test('an elbow re-picks its preset when the shapes no longer face each other', async () => {
    const e = await open(deck(glued('bentConnector3')));
    const b = named(e, 'B');
    const x = b.element.xfrm;
    // B moves to the left of A: the right site of A and the left site of B are back to back.
    const moved = { nodeId: b.element.nodeId, x: 0, y: 5 * IN, cx: x.cx, cy: x.cy, rot: 0 };
    expect(e.exec({ type: 'setTransforms', items: [moved] }).ok).toBe(true);
    expect(presetOf(e, 'C4')).toBe('bentConnector5');
    const ends = endsOf(e, 'C4');
    expect(near(ends.start, { x: 3 * IN, y: 2.5 * IN })).toBe(true);
    expect(near(ends.end, { x: 0, y: 5.5 * IN })).toBe(true);
  });

  test('a resize moves the site the connector is glued to', async () => {
    const e = await open(deck(glued('bentConnector3')));
    const a = named(e, 'A');
    const x = a.element.xfrm;
    const resized = {
      nodeId: a.element.nodeId,
      x: x.x,
      y: x.y,
      cx: x.cx + IN,
      cy: x.cy + IN,
      rot: 0,
    };
    expect(e.exec({ type: 'setTransforms', items: [resized] }).ok).toBe(true);
    expect(near(endsOf(e, 'C4').start, { x: 4 * IN, y: 3 * IN })).toBe(true);
  });

  test('a connector moved on its own lets go of its ends', async () => {
    const e = await open(deck(glued('bentConnector3')));
    e.setSelection({ kind: 'shapes', nodeIds: [named(e, 'C4').element.nodeId] });
    expect(e.exec({ type: 'nudge', dx: IN, dy: 0 }).ok).toBe(true);
    expect(slideXml(e)).not.toContain('Cxn id=');
  });

  test('the drag preview shows the connector at its new route', async () => {
    const e = await open(deck(glued('bentConnector3')));
    const b = named(e, 'B');
    const layout = e.session!.layout(0)!;
    const d = startDrag(layout, 'move', [b.element.nodeId], { x: 7 * IN, y: 3.5 * IN }, 'g')!;
    const step = dragStep(
      d,
      { x: 8 * IN, y: 5.5 * IN },
      {
        shift: false,
        snapTo: null,
        aspectLocked: () => false,
      }
    );
    const { relayoutItem } = await import('../../layout/item-layout.ts');
    preview(d, step.items, (item, xfrm) => relayoutItem(item, xfrm, e.session!.measurer));
    const c = d.shown.get(named(e, 'C4').element.nodeId);
    expect(c).toBeDefined();
    expect(near(lineEnds(c!)!.end, { x: 7 * IN, y: 5.5 * IN })).toBe(true);
    // The preview writes nothing.
    expect(findItem(e.session!.layout(0)!.items, named(e, 'C4').element.nodeId)).toBe(
      named(e, 'C4')
    );
  });
});

describe('a glued end from untrusted ids', () => {
  test('a shape id that is not an unsigned int never goes in the connector XML', async () => {
    const b = shape({ id: 3, name: 'B', x: 6 * IN, y: 3 * IN, cx: 2 * IN, cy: IN });
    const c = connector({
      id: 4,
      prst: 'straightConnector1',
      x: IN,
      y: 5 * IN,
      cx: 2 * IN,
      cy: IN,
    });
    const crafted = b.replace('id="3"', 'id="3&quot; foo=&quot;x"');
    const e = await open(buildPptx({ slides: [{ layout: 'blank', shapes: crafted + c }] }));
    const item = named(e, 'C4');
    const start = lineEnds(item)!.start;
    const d = startDrag(e.session!.layout(0), 'start', [item.element.nodeId], start, 'g')!;
    const step = dragStep(
      d,
      { x: 5.96 * IN, y: 3.47 * IN },
      { shift: false, snapTo: null, glueTo: 0.1 * IN, aspectLocked: () => false }
    );
    e.exec({ type: 'setTransforms', items: step.items });
    expect(slideXml(e)).not.toContain('foo="x"');
    expect(slideXml(e)).not.toContain('Cxn id=');
  });
});

describe('elbow segment drags', () => {
  const input = { shift: false, snapTo: null, aspectLocked: () => false };
  /** Drag segment `index` of connector `name` to slide point `to`, and release. */
  function dragSegment(
    e: PptxEditorInstance,
    name: string,
    index: 0 | 1 | 2 | 3 | 4,
    to: { x: number; y: number },
    snapTo: number | null = null
  ): ReturnType<typeof dragStep> {
    const item = named(e, name);
    // Press at the middle of the segment, as on its handle, and move to `to`.
    const [a, b] = elbowCorners(item)!.slice(index, index + 2);
    const from = apply(item.parentMatrix, (a.x + b.x) / 2, (a.y + b.y) / 2);
    const id = item.element.nodeId;
    const d = startDrag(e.session!.layout(0), `segment${index}`, [id], from, 'g')!;
    const step = dragStep(d, to, { ...input, snapTo });
    if (step.items.length)
      expect(e.exec({ type: 'setTransforms', items: step.items }).ok).toBe(true);
    return step;
  }
  // An L from (1 in, 1 in): right 4 in, then down 2 in.
  const ell = connector({ id: 4, prst: 'bentConnector2', x: IN, y: IN, cx: 4 * IN, cy: 2 * IN });

  test('an end segment adds a bend, a middle one moves, and segments in line merge', async () => {
    const e = await open(deck(ell));
    dragSegment(e, 'C4', 1, { x: 3 * IN, y: 2 * IN });
    expect(presetOf(e, 'C4')).toBe('bentConnector3');
    expect(cornersOf(e, 'C4')).toEqual([
      [1, 1],
      [3, 1],
      [3, 3],
      [5, 3],
    ]);
    // A middle segment moves with its two corners.
    dragSegment(e, 'C4', 1, { x: 4 * IN, y: 2 * IN });
    expect(cornersOf(e, 'C4')).toEqual([
      [1, 1],
      [4, 1],
      [4, 3],
      [5, 3],
    ]);
    // Back in line with the end: the segments merge, and the L comes back.
    dragSegment(e, 'C4', 1, { x: 5 * IN, y: 2 * IN });
    expect(presetOf(e, 'C4')).toBe('bentConnector2');
    expect(cornersOf(e, 'C4')).toEqual([
      [1, 1],
      [5, 1],
      [5, 3],
    ]);
  });

  test('the first segment moved down starts the route with a vertical segment', async () => {
    const e = await open(deck(ell));
    dragSegment(e, 'C4', 0, { x: 3 * IN, y: 2 * IN });
    expect(presetOf(e, 'C4')).toBe('bentConnector3');
    expect(cornersOf(e, 'C4')).toEqual([
      [1, 1],
      [1, 2],
      [5, 2],
      [5, 3],
    ]);
  });

  test('a route past five segments writes nothing', async () => {
    const four = connector({ id: 4, prst: 'bentConnector4', x: IN, y: IN, cx: 4 * IN, cy: 2 * IN });
    const e = await open(deck(four));
    dragSegment(e, 'C4', 0, { x: 2 * IN, y: 0.5 * IN });
    expect(presetOf(e, 'C4')).toBe('bentConnector5');
    // A sixth segment: no preset draws it, so the drag writes nothing.
    expect(dragSegment(e, 'C4', 0, { x: 0.5 * IN, y: IN }).items).toEqual([]);
    expect(presetOf(e, 'C4')).toBe('bentConnector5');
  });

  test('an elbow shows a handle at the middle of each long segment', async () => {
    const { GlobalWindow } = await import('happy-dom');
    const win = new GlobalWindow();
    const e = await open(deck(ell));
    const item = named(e, 'C4');
    const doc = win.document as unknown as Document;
    const nodes = handleElements(doc, [item], lineEnds(item), 9525, 'Move');
    const diamonds = nodes.filter((n) => n.getAttribute('class')?.includes('handle--adjust'));
    expect(diamonds.map((n) => n.getAttribute('data-handle'))).toEqual(['segment0', 'segment1']);
    expect(diamonds[1].getAttribute('class')).toContain('segment-x');
    expect(diamonds[1].getAttribute('d')).toStartWith(`M${5 * IN} ${2 * IN - 5 * 9525}L`);
    expect(diamonds[1].textContent).toBe('Move');
    // Each diamond has a wider hit area under it that starts the same drag.
    const hits = nodes.filter((n) => n.getAttribute('class')?.includes('handle-hit'));
    expect(hits.map((n) => n.getAttribute('data-handle'))).toEqual(['segment0', 'segment1']);
    expect(Number(hits[1].getAttribute('r'))).toBe(11 * 9525);
    // Every hit area paints under every diamond, and the end points paint last.
    const kinds = nodes.map((n) => (n.getAttribute('class')?.includes('hit') ? 'hit' : 'other'));
    expect(kinds.lastIndexOf('hit')).toBeLessThan(nodes.indexOf(diamonds[0]));
    expect(nodes.slice(-2).map((n) => n.getAttribute('data-handle'))).toEqual(['start', 'end']);
    await win.happyDOM.close();
  });

  test('with smart guides off, a segment still comes in line within the merge reach', async () => {
    const e = await open(deck(ell));
    dragSegment(e, 'C4', 1, { x: 3 * IN, y: 2 * IN });
    const item = named(e, 'C4');
    const [a, b] = elbowCorners(item)!.slice(1, 3);
    const from = { x: (a.x + b.x) / 2, y: (a.y + b.y) / 2 };
    const d = startDrag(e.session!.layout(0), 'segment1', [item.element.nodeId], from, 'g')!;
    const near = { x: 4.99 * IN, y: 2 * IN };
    const step = dragStep(d, near, { ...input, snapTo: null, mergeTo: 0.02 * IN });
    expect(e.exec({ type: 'setTransforms', items: step.items }).ok).toBe(true);
    expect(presetOf(e, 'C4')).toBe('bentConnector2');
  });

  test('a segment near another corner line snaps to it, so a bend comes out', async () => {
    const e = await open(deck(ell));
    dragSegment(e, 'C4', 1, { x: 3 * IN, y: 2 * IN });
    dragSegment(e, 'C4', 1, { x: 4.95 * IN, y: 2 * IN }, 0.1 * IN);
    expect(presetOf(e, 'C4')).toBe('bentConnector2');
    // Out of snap distance, it stays where the pointer is.
    dragSegment(e, 'C4', 1, { x: 4.5 * IN, y: 2 * IN }, 0.1 * IN);
    expect(presetOf(e, 'C4')).toBe('bentConnector3');
  });

  test('a middle segment never snaps onto a glued end and runs along the shape', async () => {
    // From A's right site (3 in, 2.5 in) to B's left site (6 in, 3.5 in): right, down, right.
    const z = connector({
      id: 4,
      prst: 'bentConnector3',
      x: 3 * IN,
      y: 2.5 * IN,
      cx: 3 * IN,
      cy: IN,
      st: [2, 3],
      end: [3, 1],
    });
    const e = await open(deck(z));
    // Near B's side: a snap to its line would drop the run into B, so the segment stays put.
    dragSegment(e, 'C4', 1, { x: 5.95 * IN, y: 3 * IN }, 0.1 * IN);
    expect(presetOf(e, 'C4')).toBe('bentConnector3');
    expect(cornersOf(e, 'C4')).toEqual([
      [3, 2.5],
      [5.95, 2.5],
      [5.95, 3.5],
      [6, 3.5],
    ]);
  });

  test('a glued end keeps a short run into its site before the new bend', async () => {
    // An L from (1 in, 1 in) to the top site of B at (7 in, 3 in): right, then down into B.
    const glued = connector({
      id: 4,
      prst: 'bentConnector2',
      x: IN,
      y: IN,
      cx: 6 * IN,
      cy: 2 * IN,
      end: [3, 0],
    });
    const e = await open(deck(glued));
    dragSegment(e, 'C4', 1, { x: 5 * IN, y: 2 * IN });
    expect(presetOf(e, 'C4')).toBe('bentConnector4');
    expect(cornersOf(e, 'C4')).toEqual([
      [1, 1],
      [5, 1],
      [5, 2.75],
      [7, 2.75],
      [7, 3],
    ]);
    expect(slideXml(e)).toContain('<a:endCxn id="3" idx="0"/>');
  });

  test('a corner on an end makes no segment: a drag never moves the end', async () => {
    // adj1 = 0 puts the first corner on the start: the route is an L from (1 in, 1 in).
    const flat = connector({
      id: 4,
      prst: 'bentConnector3',
      x: IN,
      y: IN,
      cx: 4 * IN,
      cy: 2 * IN,
    }).replace('<a:avLst/>', '<a:avLst><a:gd name="adj1" fmla="val 0"/></a:avLst>');
    const e = await open(deck(flat));
    expect(elbowCorners(named(e, 'C4'))!.length).toBe(3);
    dragSegment(e, 'C4', 0, { x: 2 * IN, y: 2 * IN });
    expect(cornersOf(e, 'C4')[0]).toEqual([1, 1]);
    expect(cornersOf(e, 'C4').at(-1)).toEqual([5, 3]);
  });

  test('a press beside the handle moves the segment only as far as the pointer', async () => {
    const e = await open(deck(ell));
    const item = named(e, 'C4');
    // Press 0.1 in left of the vertical segment's middle, and do not move.
    const press = { x: 4.9 * IN, y: 2 * IN };
    const d = startDrag(e.session!.layout(0), 'segment1', [item.element.nodeId], press, 'g')!;
    // The route stays where it was, so the drag has nothing to write.
    expect(dragStep(d, press, input).items).toEqual([]);
  });

  test('a straight elbow dragged out and back writes nothing', async () => {
    // Level ends: a bentConnector3 with no height, drawn as one straight segment.
    const level = connector({ id: 4, prst: 'bentConnector3', x: IN, y: IN, cx: 4 * IN, cy: 0 });
    const e = await open(deck(level));
    const item = named(e, 'C4');
    const from = { x: 3 * IN, y: IN };
    const d = startDrag(e.session!.layout(0), 'segment0', [item.element.nodeId], from, 'g')!;
    const out = dragStep(d, { x: 3 * IN, y: 2 * IN }, input);
    expect(out.items).toHaveLength(1);
    d.pending = out.items;
    // Back near its line, with snapping: the segment snaps home, and the bend goes.
    const back = dragStep(d, { x: 3 * IN, y: 1.05 * IN }, { ...input, snapTo: 0.1 * IN });
    expect(back.items).toEqual([]);
  });

  test('an end segment of five shows a handle when it can come in line with another', async () => {
    const { GlobalWindow } = await import('happy-dom');
    const win = new GlobalWindow();
    // Corners (1,1) (2,1) (2,1.5) (4,1.5) (4,3) (5,3), in inches.
    const five = connector({
      id: 4,
      prst: 'bentConnector5',
      x: IN,
      y: IN,
      cx: 4 * IN,
      cy: 2 * IN,
    }).replace(
      '<a:avLst/>',
      '<a:avLst><a:gd name="adj1" fmla="val 25000"/><a:gd name="adj2" fmla="val 25000"/>' +
        '<a:gd name="adj3" fmla="val 75000"/></a:avLst>'
    );
    const e = await open(deck(five));
    const item = named(e, 'C4');
    const doc = win.document as unknown as Document;
    const shown = handleElements(doc, [item], lineEnds(item), 9525, 'Move')
      .filter((n) => n.getAttribute('class')?.includes('handle--adjust'))
      .map((n) => n.getAttribute('data-handle'));
    expect(shown).toContain('segment0');
    // A free place adds a sixth segment, so nothing changes; in line with the next run, it merges.
    expect(dragSegment(e, 'C4', 0, { x: 1.5 * IN, y: 0.5 * IN }).items).toEqual([]);
    dragSegment(e, 'C4', 0, { x: 1.5 * IN, y: 1.5 * IN });
    expect(presetOf(e, 'C4')).toBe('bentConnector4');
    await win.happyDOM.close();
  });

  test('a connector turned off the axes shows no segment handles', async () => {
    const { GlobalWindow } = await import('happy-dom');
    const win = new GlobalWindow();
    const turned = connector({
      id: 4,
      prst: 'bentConnector3',
      x: IN,
      y: IN,
      cx: 4 * IN,
      cy: 2 * IN,
    }).replace('<a:xfrm>', '<a:xfrm rot="2700000">');
    const e = await open(deck(turned));
    const item = named(e, 'C4');
    expect(elbowCorners(item)).toBeNull();
    const doc = win.document as unknown as Document;
    const nodes = handleElements(doc, [item], lineEnds(item), 9525, 'Move');
    expect(nodes.map((n) => n.getAttribute('data-handle'))).toEqual(['start', 'end']);
    await win.happyDOM.close();
  });

  test('no segment handle sits under an end point of a narrow curve', async () => {
    const { GlobalWindow } = await import('happy-dom');
    const win = new GlobalWindow();
    const px = 9525;
    const narrow = connector({
      id: 4,
      prst: 'curvedConnector3',
      x: IN,
      y: IN,
      cx: 0.6 * IN,
      cy: 3 * IN,
    });
    const e = await open(deck(narrow));
    const item = named(e, 'C4');
    const ends = lineEnds(item)!;
    const doc = win.document as unknown as Document;
    const hits = handleElements(doc, [item], ends, px, 'Move').filter((n) =>
      n.getAttribute('class')?.includes('handle-hit')
    );
    for (const h of hits) {
      const at = { x: Number(h.getAttribute('cx')), y: Number(h.getAttribute('cy')) };
      for (const end of [ends.start, ends.end])
        expect(Math.hypot(at.x - end.x, at.y - end.y)).toBeGreaterThanOrEqual(16 * px);
    }
    await win.happyDOM.close();
  });

  test('a curve shows its segment handles on the drawn curve', async () => {
    const { GlobalWindow } = await import('happy-dom');
    const win = new GlobalWindow();
    const curve = connector({
      id: 4,
      prst: 'curvedConnector3',
      x: IN,
      y: IN,
      cx: 4 * IN,
      cy: 2 * IN,
    });
    const e = await open(deck(curve));
    const item = named(e, 'C4');
    const doc = win.document as unknown as Document;
    const nodes = handleElements(doc, [item], lineEnds(item), 9525, 'Move');
    const hits = nodes.filter((n) => n.getAttribute('class')?.includes('handle-hit'));
    expect(hits).toHaveLength(3);
    // The first handle is on the curve, not at the elbow middle (2 in, 1 in) off the curve.
    const at = { x: Number(hits[0].getAttribute('cx')), y: Number(hits[0].getAttribute('cy')) };
    expect(near(at, { x: 2 * IN, y: IN }, 0.05 * IN)).toBe(false);
    if (item.kind !== 'shape') throw new Error('kind');
    const [m, c] = item.geometry.paths[0].commands;
    if (m.op !== 'M' || c.op !== 'C') throw new Error('path');
    const onCurve = (t: number) => {
      const u = 1 - t;
      const f = (s: number, a: number, b: number, z: number) =>
        u * u * u * s + 3 * u * u * t * a + 3 * u * t * t * b + t * t * t * z;
      return apply(item.matrix, f(m.x, c.x1, c.x2, c.x), f(m.y, c.y1, c.y2, c.y));
    };
    const gap = Math.min(
      ...Array.from({ length: 101 }, (_, k) => onCurve(k / 100)).map((p) =>
        Math.hypot(p.x - at.x, p.y - at.y)
      )
    );
    expect(gap).toBeLessThan(0.02 * IN);
    await win.happyDOM.close();
  });
});
