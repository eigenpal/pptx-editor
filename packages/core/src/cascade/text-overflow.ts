// The overflow values of a text body: `vertOverflow` (ST_TextVertOverflowType, ECMA-376 Part 1,
// 20.1.10.84) and `horzOverflow` (ST_TextHorzOverflowType, 20.1.10.69), on `a:bodyPr`
// (CT_TextBodyProperties, 21.1.2.1.1) and `a:tcPr` (CT_TableCellProperties, 21.1.3.17; a cell
// has no `vertOverflow`). An absent or unknown value reads as the default, `overflow`.

import type { BodyProps } from './types.ts';

/**
 * The overflow fields of a body, from `read`, which gives an attribute's value along the
 * placeholder chain, and `own`, which reads the body's own `a:bodyPr` only.
 */
export function textOverflowOf(
  read: (name: string) => string | undefined,
  own: (name: string) => string | undefined = read
): Pick<BodyProps, 'vertOverflow' | 'vertOverflowInherited' | 'horzOverflow'> {
  const vert = read('vertOverflow');
  const cut = vert === 'clip' || vert === 'ellipsis';
  return {
    ...(cut ? { vertOverflow: vert } : {}),
    ...(cut && own('vertOverflow') === undefined ? { vertOverflowInherited: true as const } : {}),
    ...(read('horzOverflow') === 'clip' ? { horzOverflow: 'clip' as const } : {}),
  };
}
