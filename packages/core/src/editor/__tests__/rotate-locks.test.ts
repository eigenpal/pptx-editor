import { describe, expect, test } from 'bun:test';
import { PNG } from 'pngjs';
import { buildPptx, cell, group, shape, table } from '../../../../../scripts/fixtures/builder.ts';
import { readPptx, serializeXmlPart, xmlPartOf } from '../../store/index.ts';
import {
  createPptxEditor,
  slotOptionState,
  toolbarCommandState,
  type PptxEditorInstance,
} from '../index.ts';

// Rotate Right 90° and Rotate Left 90° respect `noRot` (ECMA-376 Part 1, 20.1.2.2.34 spLocks
// `CT_ShapeLocking`, 20.1.2.2.31 picLocks `CT_PictureLocking`, 20.1.2.2.21 grpSpLocks
// `CT_GroupLocking`, 20.1.2.2.11 cxnSpLocks `CT_ConnectorLocking`), as the canvas does: a
// selection that holds a table or a locked element does not turn at all. Flips stay.

const IN = 914_400;
const R_IMAGE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image';

const locked = (xml: string, value = '1'): string =>
  xml.replace('<p:cNvSpPr/>', `<p:cNvSpPr><a:spLocks noRot="${value}"/></p:cNvSpPr>`);

const PIC =
  '<p:pic><p:nvPicPr><p:cNvPr id="20" name="Picture"/>' +
  '<p:cNvPicPr><a:picLocks noRot="1"/></p:cNvPicPr><p:nvPr/></p:nvPicPr>' +
  '<p:blipFill><a:blip r:embed="rIdImg"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>' +
  `<p:spPr><a:xfrm><a:off x="${IN}" y="${4 * IN}"/><a:ext cx="${IN}" cy="${IN}"/></a:xfrm>` +
  '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>';

const CXN =
  '<p:cxnSp><p:nvCxnSpPr><p:cNvPr id="30" name="Connector"/>' +
  '<p:cNvCxnSpPr><a:cxnSpLocks noRot="1"/></p:cNvCxnSpPr><p:nvPr/></p:nvCxnSpPr>' +
  `<p:spPr><a:xfrm><a:off x="${4 * IN}" y="${4 * IN}"/><a:ext cx="${IN}" cy="${IN}"/></a:xfrm>` +
  '<a:prstGeom prst="straightConnector1"><a:avLst/></a:prstGeom></p:spPr></p:cxnSp>';

const GRP = group(
  { id: 40, name: 'Group', x: 6 * IN, y: 4 * IN, cx: 2 * IN, cy: IN },
  shape({ id: 41, name: 'G1', x: 6 * IN, y: 4 * IN, cx: IN, cy: IN }) +
    shape({ id: 42, name: 'G2', x: 7 * IN, y: 4 * IN, cx: IN, cy: IN })
).replace('<p:cNvGrpSpPr/>', '<p:cNvGrpSpPr><a:grpSpLocks noRot="1"/></p:cNvGrpSpPr>');

const TABLE = table({
  id: 50,
  x: 9 * IN,
  y: IN,
  cx: 2 * IN,
  cy: IN,
  columns: [2 * IN],
  tblPr: '<a:tblPr/>',
  rows: `<a:tr h="${IN}">${cell('x')}</a:tr>`,
});

function png(): Uint8Array {
  const img = new PNG({ width: 8, height: 8 });
  img.data.fill(200);
  return new Uint8Array(PNG.sync.write(img));
}

async function open(): Promise<PptxEditorInstance> {
  const e = createPptxEditor({ fixedMeasurer: true, substitutes: false });
  const bytes = buildPptx({
    slides: [
      {
        layout: 'blank',
        rels: [['rIdImg', R_IMAGE, '../media/image1.png']],
        shapes:
          shape({ id: 2, name: 'Free', x: IN, y: IN, cx: IN, cy: IN }) +
          locked(shape({ id: 3, name: 'Locked', x: 3 * IN, y: IN, cx: IN, cy: IN })) +
          locked(shape({ id: 4, name: 'Zero', x: 5 * IN, y: IN, cx: IN, cy: IN }), '0') +
          PIC +
          CXN +
          GRP +
          TABLE,
      },
    ],
    media: [{ name: 'image1.png', bytes: png(), contentType: 'image/png' }],
  });
  expect((await e.load(bytes)).ok).toBe(true);
  return e;
}

const ids = (e: PptxEditorInstance): Record<string, string> =>
  Object.fromEntries(e.snapshot().shapes!.map((s) => [s.name, s.nodeId]));
const slideXml = (e: PptxEditorInstance): string =>
  serializeXmlPart(xmlPartOf(e.session!.store.package, e.session!.info.slides[0].partName)!);
const rotOf = (e: PptxEditorInstance, id: string): number =>
  e.session!.layout(0)!.items.find((i) => i.element.nodeId === id)!.element.xfrm.rot;

const TURNS = [
  { type: 'rotateObjects', degrees: 90 },
  { type: 'rotateObjects', degrees: -90 },
] as const;

describe('Rotate Right 90° and Rotate Left 90° with noRot locks', () => {
  for (const name of ['Locked', 'Picture', 'Connector', 'Group'])
    test(`a ${name} with noRot does not turn, and the slide is unchanged`, async () => {
      const e = await open();
      e.setSelection({ kind: 'shapes', nodeIds: [ids(e)[name]!] });
      const before = slideXml(e);
      for (const command of TURNS) {
        expect(e.can(command)).toEqual({ ok: false, reason: 'disabled.shapeRotationLocked' });
        expect(e.exec(command).ok).toBe(false);
      }
      expect(slideXml(e)).toBe(before);
    });

  test('a mixed selection refuses as a whole: the unlocked shape keeps its rotation', async () => {
    const e = await open();
    const n = ids(e);
    e.setSelection({ kind: 'shapes', nodeIds: [n.Free!, n.Locked!] });
    const before = slideXml(e);
    expect(e.exec({ type: 'rotateObjects', degrees: 90 })).toMatchObject({
      ok: false,
      reason: 'disabled.shapeRotationLocked',
    });
    expect(slideXml(e)).toBe(before);
    expect(rotOf(e, n.Free!)).toBe(0);
  });

  test('noRot="0" and no lock turn; one undo restores both', async () => {
    const e = await open();
    const n = ids(e);
    e.setSelection({ kind: 'shapes', nodeIds: [n.Free!, n.Zero!] });
    expect(e.exec({ type: 'rotateObjects', degrees: 90 }).ok).toBe(true);
    expect([rotOf(e, n.Free!), rotOf(e, n.Zero!)]).toEqual([90, 90]);
    expect(e.exec({ type: 'undo' }).ok).toBe(true);
    expect([rotOf(e, n.Free!), rotOf(e, n.Zero!)]).toEqual([0, 0]);
  });

  test('a table in the selection refuses a turn, as the canvas shows no rotation handle', async () => {
    const e = await open();
    const n = ids(e);
    e.setSelection({ kind: 'shapes', nodeIds: [n.Free!, n['Table 49']!] });
    expect(e.can({ type: 'rotateObjects', degrees: 90 })).toEqual({
      ok: false,
      reason: 'disabled.unsupportedElement',
    });
    // A flip still skips the table and mirrors the shape.
    expect(e.exec({ type: 'flipObjects', axis: 'horizontal' }).ok).toBe(true);
    expect(slideXml(e)).toContain('flipH="1"');
  });

  test('a locked shape still flips: the locks have no flip attribute', async () => {
    const e = await open();
    const n = ids(e);
    e.setSelection({ kind: 'shapes', nodeIds: [n.Free!, n.Locked!] });
    expect(e.exec({ type: 'flipObjects', axis: 'vertical' }).ok).toBe(true);
    expect(slideXml(e).match(/flipV="1"/g)).toHaveLength(2);
    expect(readPptx(e.save()!).ok).toBe(true);
  });
});

describe('the Rotate menu state', () => {
  test('a locked selection keeps the menu on, with the turns off and the flips on', async () => {
    const e = await open();
    const n = ids(e);
    e.setSelection({ kind: 'shapes', nodeIds: [n.Free!, n.Locked!] });
    expect(toolbarCommandState(e, 'arrange.rotate').enabled).toBe(true);
    for (const value of ['right90', 'left90'])
      expect(slotOptionState(e, 'arrange.rotate', value)).toEqual({
        enabled: false,
        reason: 'disabled.shapeRotationLocked',
      });
    for (const value of ['flipVertical', 'flipHorizontal'])
      expect(slotOptionState(e, 'arrange.rotate', value).enabled).toBe(true);
  });

  test('an unlocked selection has every row on; no selection turns the menu off', async () => {
    const e = await open();
    e.setSelection({ kind: 'shapes', nodeIds: [ids(e).Free!] });
    for (const value of ['right90', 'left90', 'flipVertical', 'flipHorizontal'])
      expect(slotOptionState(e, 'arrange.rotate', value).enabled).toBe(true);
    e.setSelection({ kind: 'none' });
    expect(toolbarCommandState(e, 'arrange.rotate')).toMatchObject({
      enabled: false,
      disabledReason: 'disabled.noSelection',
    });
  });

  test('a table alone turns the whole menu off', async () => {
    const e = await open();
    e.setSelection({ kind: 'shapes', nodeIds: [ids(e)['Table 49']!] });
    expect(toolbarCommandState(e, 'arrange.rotate')).toMatchObject({
      enabled: false,
      disabledReason: 'disabled.unsupportedElement',
    });
  });
});

describe('setTransform and setTransforms with noRot locks', () => {
  const box = (e: PptxEditorInstance, id: string) => {
    const x = e.session!.layout(0)!.items.find((i) => i.element.nodeId === id)!.element.xfrm;
    return { nodeId: id, x: x.x, y: x.y, cx: x.cx, cy: x.cy, rot: x.rot };
  };

  test('a new rotation is refused; a move, a resize, or a full turn passes', async () => {
    const e = await open();
    const id = ids(e).Locked!;
    const at = box(e, id);
    expect(e.can({ type: 'setTransform', ...at, rot: 45 })).toEqual({
      ok: false,
      reason: 'disabled.shapeRotationLocked',
    });
    expect(e.exec({ type: 'setTransform', ...at, x: at.x + IN, cx: 2 * IN }).ok).toBe(true);
    expect(box(e, id)).toMatchObject({ x: at.x + IN, cx: 2 * IN, rot: 0 });
    // 360° is the stored angle 0: no rotation change.
    expect(e.can({ type: 'setTransform', ...box(e, id), x: at.x, rot: 360 }).ok).toBe(true);
  });

  test('setTransforms refuses as a whole when one item turns a locked element', async () => {
    const e = await open();
    const n = ids(e);
    const before = slideXml(e);
    const items = [
      { ...box(e, n.Free!), rot: 30 },
      { ...box(e, n.Locked!), rot: 30 },
    ];
    expect(e.exec({ type: 'setTransforms', items })).toMatchObject({
      ok: false,
      reason: 'disabled.shapeRotationLocked',
    });
    expect(slideXml(e)).toBe(before);
    expect(e.exec({ type: 'setTransforms', items: [items[0]!] }).ok).toBe(true);
    expect(rotOf(e, n.Free!)).toBe(30);
  });

  test('a connector reroute of a locked connector passes: its rot is the route direction', async () => {
    const e = await open();
    const id = ids(e).Connector!;
    const at = box(e, id);
    // A plain turn is refused; the same rot with a route (`fitElbow` writes 0 or 90) passes.
    expect(e.can({ type: 'setTransforms', items: [{ ...at, rot: 90 }] }).ok).toBe(false);
    const items = [{ ...at, rot: 90, connector: { preset: 'bentConnector3' } }];
    expect(e.exec({ type: 'setTransforms', items }).ok).toBe(true);
    expect(rotOf(e, id)).toBe(90);
  });
});
