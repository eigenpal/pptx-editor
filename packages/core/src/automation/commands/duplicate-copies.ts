// Duplicate, as Ctrl+D or as a copy drag (`duplicate` with `items`).
//
// A copy drag gives each original's box at the drop point. The copies go in with no offset,
// then move to those boxes in the same batch: one transaction and one undo step. The originals
// and the connectors glued to them stay. A copied connector keeps each end glued to a copied
// shape and lets go of the other ends, as a moved connector does (`writeConnectors`).

import type { TransformItem } from '../../contracts/neutral.ts';
import type { LayoutItem } from '../../layout/index.ts';
import { placeShapes } from './connector-edits.ts';
import { CommandRefusal, type OpBatch } from './op-batch.ts';
import { duplicateShapes } from './shape-commands.ts';
import { writeCopiedTableMarkers } from './table-repair.ts';

/**
 * Copy the shapes `ids` right above each original; returns the copies' ids. Without `items`,
 * each copy is 0.25 in down and right. With `items` (one box per original, by node id, in file
 * coordinates), each copy takes the box of its original's item. `layout` is the slide's layout
 * before the edit.
 */
export function duplicateCopies(
  batch: OpBatch,
  part: string,
  ids: readonly string[],
  items: readonly TransformItem[] | undefined,
  layout: readonly LayoutItem[]
): string[] {
  const out = duplicateShapes(batch, part, ids, items ? 0 : undefined);
  if (items) {
    const copyOf = new Map(ids.map((id, i) => [id, out[i]!]));
    const moved = items.map((t) => {
      const nodeId = copyOf.get(t.nodeId);
      if (!nodeId) throw new CommandRefusal('errors.unsupported', 'transform');
      return { ...t, nodeId };
    });
    // One box for each copy: a copy with no box would sit on its original.
    if (moved.length !== ids.length || new Set(moved.map((t) => t.nodeId)).size !== ids.length)
      throw new CommandRefusal('errors.unsupported', 'transform');
    placeShapes(batch, part, moved, layout);
  }
  writeCopiedTableMarkers(batch, part, out);
  return out;
}
