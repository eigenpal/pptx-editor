// The overflow values of a text body: `vertOverflow` (ST_TextVertOverflowType, ECMA-376 Part 1,
// 20.1.10.84) and `horzOverflow` (ST_TextHorzOverflowType, 20.1.10.69), on `a:bodyPr`
// (CT_TextBodyProperties, 21.1.2.1.1) and `a:tcPr` (CT_TableCellProperties, 21.1.3.17; a cell
// has no `vertOverflow`). An absent or unknown value reads as the default, `overflow`.

import type { BodyProps } from './types.ts';

/** The overflow fields of a body, from `read`, which gives an attribute's value. */
export function textOverflowOf(
  read: (name: string) => string | undefined
): Pick<BodyProps, 'vertOverflow' | 'horzOverflow'> {
  const vert = read('vertOverflow');
  return {
    ...(vert === 'clip' || vert === 'ellipsis' ? { vertOverflow: vert } : {}),
    ...(read('horzOverflow') === 'clip' ? { horzOverflow: 'clip' as const } : {}),
  };
}
