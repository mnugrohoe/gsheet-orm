// src/drivers/arrange.ts
function moveColumnRequests(sheetId, startColumnIndex, header, order) {
  const named = order.filter((n, i) => header.includes(n) && order.indexOf(n) === i);
  const rest = header.filter((n) => n && !named.includes(n));
  const blanks = header.filter((n) => !n);
  const target = [...named, ...rest, ...blanks];
  const current = [...header];
  const from = header.map((_, i) => i);
  const requests = [];
  for (let i = 0; i < target.length; i++) {
    if (!target[i]) break;
    const j = current.indexOf(target[i], i);
    if (j === i) continue;
    requests.push({
      moveDimension: {
        source: { sheetId, dimension: "COLUMNS", startIndex: startColumnIndex + j, endIndex: startColumnIndex + j + 1 },
        destinationIndex: startColumnIndex + i
      }
    });
    current.splice(i, 0, ...current.splice(j, 1));
    from.splice(i, 0, ...from.splice(j, 1));
  }
  return { requests, header: current, from };
}

export {
  moveColumnRequests
};
//# sourceMappingURL=chunk-4CIF6URE.js.map