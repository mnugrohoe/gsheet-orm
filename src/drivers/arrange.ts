/**
 * The moveDimension requests that put a header into `order`. Names in `order` come first, in that
 * order; the other columns keep their order after them, and blank header cells stay last. The
 * requests run one after another in a single batchUpdate, so each index is the position at that step.
 */
export function moveColumnRequests(
  sheetId: number,
  startColumnIndex: number,
  header: string[],
  order: string[],
): { requests: unknown[]; header: string[]; from: number[] } {
  const named = order.filter((n, i) => header.includes(n) && order.indexOf(n) === i);
  const rest = header.filter((n) => n && !named.includes(n));
  const blanks = header.filter((n) => !n);
  const target = [...named, ...rest, ...blanks];

  const current = [...header];
  /** The original position of the column now at each index. */
  const from = header.map((_, i) => i);
  const requests: unknown[] = [];
  for (let i = 0; i < target.length; i++) {
    // blank cells are not unique by name: they need no move once the named ones are in front
    if (!target[i]) break;
    const j = current.indexOf(target[i]!, i);
    if (j === i) continue;
    requests.push({
      moveDimension: {
        source: { sheetId, dimension: "COLUMNS", startIndex: startColumnIndex + j, endIndex: startColumnIndex + j + 1 },
        destinationIndex: startColumnIndex + i,
      },
    });
    current.splice(i, 0, ...current.splice(j, 1));
    from.splice(i, 0, ...from.splice(j, 1));
  }
  return { requests, header: current, from };
}
