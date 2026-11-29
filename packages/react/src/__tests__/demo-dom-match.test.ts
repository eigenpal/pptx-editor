// The node matches of the demo driver (`scripts/test/demo-dom.ts`), which both adapters' demo
// tests use. They compare short labels, so a failed match never prints a node: a printed node
// on a mounted demo took many seconds and gigabytes, and the failure went missing.

import { afterEach, describe, expect, test } from 'bun:test';
import { expectNone, expectSame, nodeLabel } from '../../../../scripts/test/demo-dom.ts';

function node(tag: string, id = '', classes: string[] = []): HTMLElement {
  const el = document.createElement(tag);
  if (id) el.id = id;
  el.classList.add(...classes);
  document.body.append(el);
  return el;
}

afterEach(() => document.body.replaceChildren());

describe('demo driver node matches', () => {
  test('a label names the tag, the id, and the classes', () => {
    expect(nodeLabel(node('aside', 'side', ['pptx-panel', 'open']))).toBe(
      '<aside#side.pptx-panel.open>'
    );
    expect(nodeLabel(node('button'))).toBe('<button>');
    expect(nodeLabel(null)).toBe('null');
    expect(nodeLabel(undefined)).toBe('null');
  });

  test('expectNone passes on no node and fails with the label of a node', () => {
    expectNone(null);
    expectNone(undefined);
    const panel = node('aside', '', ['pptx-panel']);
    expect(() => expectNone(panel)).toThrow('<aside.pptx-panel>');
  });

  test('expectSame passes on the same node and fails on another one with an equal label', () => {
    const a = node('button', '', ['demo-btn']);
    const b = node('button', '', ['demo-btn']);
    expectSame(a, a);
    expectSame(null, null);
    expect(() => expectSame(b, a)).toThrow('<button.demo-btn>');
    expect(() => expectSame(null, a)).toThrow('null');
    expect(() => expectSame(a, null)).toThrow('<button.demo-btn>');
  });
});
