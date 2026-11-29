// The shape being edited shows all of its text. A body with `a:bodyPr@vertOverflow="clip"` or
// `"ellipsis"`, or `@horzOverflow="clip"` (ECMA-376 Part 1, 21.1.2.1.1), cuts off the text
// that does not fit its frame (`TextLayout.overflow`). While the caret is in it, every line
// paints, so the caret, the selection, and a find match in the hidden text stay in view.
// When the edit ends, the shape paints cut off again. The file is not changed.

import type { EditorSelection } from '../contracts/index.ts';
import type { LayoutItem, SlideLayout } from '../layout/index.ts';
import { editedText } from './surface-geometry.ts';

/** Whether `item` is the shape whose text is edited: by its id, or by its diagram node. */
type Edited = (item: LayoutItem) => boolean;

/** `items` with the overflow of the edited shape left out, or `items` when none has one. */
function uncut(
  items: readonly LayoutItem[],
  edited: Edited,
  diagramNode?: string
): readonly LayoutItem[] {
  let changed = false;
  const out = items.map((item): LayoutItem => {
    if (item.kind === 'group') {
      const children = uncut(item.children, edited, diagramNode);
      if (children === item.children) return item;
      changed = true;
      return { ...item, children };
    }
    // Diagram text is edited in its frame: the drawing's shape of the edited node shows all.
    if (item.kind === 'frame' && item.drawing && diagramNode && edited(item)) {
      const node = (it: LayoutItem): boolean =>
        it.kind === 'shape' && it.element.diagramNode === diagramNode;
      const drawing = uncut(item.drawing, node);
      if (drawing === item.drawing) return item;
      changed = true;
      return { ...item, drawing };
    }
    if (item.kind !== 'shape' || !edited(item) || !item.text?.overflow) return item;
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
  selection: EditorSelection
) => SlideLayout {
  let last: { layout: SlideLayout; editing: string | null; out: SlideLayout } | null = null;
  return (layout, selection) => {
    // A table cell's clip stays: its lines are all there, and the caret stays in the cell.
    // A viewer's text selection (a find match, a link) shows all lines too.
    const editing = editedText(selection) ?? null;
    const diagramNode = editing && selection.kind === 'text' ? selection.diagramNode : undefined;
    const key = editing && diagramNode ? `${editing}\u0000${diagramNode}` : editing;
    if (last && last.layout === layout && last.editing === key) return last.out;
    const items = editing
      ? uncut(layout.items, (it) => it.element.nodeId === editing, diagramNode)
      : layout.items;
    const out = items === layout.items ? layout : { ...layout, items };
    last = { layout, editing: key, out };
    return out;
  };
}
