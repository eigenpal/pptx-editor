// The shape being edited shows all of its text. A body with `a:bodyPr@vertOverflow="clip"` or
// `"ellipsis"`, or `@horzOverflow="clip"` (ECMA-376 Part 1, 21.1.2.1.1), cuts off the text
// that does not fit its frame (`TextLayout.overflow`). While the caret is in it, every line
// paints, so the caret, the selection, and a find match in the hidden text stay in view.
// When the edit ends, the shape paints cut off again. The file is not changed.

import type { EditorSelection } from '../contracts/index.ts';
import type { LayoutItem, SlideLayout } from '../layout/index.ts';

/** `items` with the overflow of shape `nodeId` left out, or `items` when none has one. */
function uncut(items: readonly LayoutItem[], nodeId: string): readonly LayoutItem[] {
  let changed = false;
  const out = items.map((item): LayoutItem => {
    if (item.kind === 'group') {
      const children = uncut(item.children, nodeId);
      if (children === item.children) return item;
      changed = true;
      return { ...item, children };
    }
    if (item.kind !== 'shape' || item.element.nodeId !== nodeId || !item.text?.overflow)
      return item;
    changed = true;
    const { overflow: _cut, ...text } = item.text;
    return { ...item, text };
  });
  return changed ? out : items;
}

/**
 * The paint of a slide with the shape that `selection` edits showing all of its text. Returns
 * the same layout object while the layout and the edited shape stay the same, so the slide
 * painter keeps its nodes.
 */
export function editedOverflowPaint(): (
  layout: SlideLayout,
  selection: EditorSelection,
  readOnly: boolean
) => SlideLayout {
  let last: { layout: SlideLayout; editing: string | null; out: SlideLayout } | null = null;
  return (layout, selection, readOnly) => {
    // A table cell's clip stays: its lines are all there, and the caret stays in the cell.
    const editing =
      !readOnly && selection.kind === 'text' && !selection.cell ? selection.nodeId : null;
    if (last && last.layout === layout && last.editing === editing) return last.out;
    const items = editing ? uncut(layout.items, editing) : layout.items;
    const out = items === layout.items ? layout : { ...layout, items };
    last = { layout, editing, out };
    return out;
  };
}
