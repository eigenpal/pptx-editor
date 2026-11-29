// Text frame anchoring through the automation host: `readTextFrame` reports where layout places
// the text (ST_TextAnchoringType, ECMA-376 Part 1, 20.1.10.60).

import { describe, expect, test } from 'bun:test';
import { buildPptx, para, run, shape } from '../../../../../scripts/fixtures/builder.ts';
import { createServerAutomationHost, type AutomationHost } from '../index.ts';

const IN = 914_400;

function hostWith(bodyPr: string): AutomationHost {
  const bytes = buildPptx({
    slides: [
      {
        layout: 'blank',
        shapes: shape({ id: 2, x: IN, y: IN, cx: 2 * IN, cy: IN, text: para(run('Text')), bodyPr }),
      },
    ],
  });
  const opened = createServerAutomationHost(bytes);
  if (!opened.ok) throw new Error(JSON.stringify(opened.error));
  return opened.host;
}

function textFrame(host: AutomationHost): unknown {
  const response = host.execute({
    operations: [
      { op: 'getSlide', key: { index: 0 } },
      { op: 'getShape', container: { result: 0 }, key: { index: 0 } },
      { op: 'readTextFrame', shape: { result: 1 } },
    ],
  });
  if (!response.ok) throw new Error(JSON.stringify(response.results));
  const last = response.results[2];
  return last.status === 'ok' ? last.value : null;
}

describe('automation host: text frame anchoring', () => {
  test('reads `just` and `dist` as bottom, where layout places the text', () => {
    for (const [attrs, expected] of [
      [' anchor="just"', 'b'],
      [' anchor="dist" anchorCtr="1"', 'bCentered'],
      [' anchor="ctr" anchorCtr="true"', 'ctrCentered'],
    ])
      expect(
        textFrame(hostWith(`<a:bodyPr wrap="square"${attrs}><a:noAutofit/></a:bodyPr>`))
      ).toMatchObject({ textFrame: { verticalAlignment: expected } });
  });
});
