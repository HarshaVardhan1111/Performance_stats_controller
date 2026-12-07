// The order of whole processes in the Processes tab. Ids: "b:<start row>" for a
// process already in the file, "n:<uid>" for a new process not yet applied.

const blocksOf = (layout) => layout.groups.filter((g) => g.kind === 'process');

/** Row right after the last process: where "add a process at the end" lands. */
export function processesEnd(layout) {
  const blocks = blocksOf(layout);
  return blocks.length ? blocks[blocks.length - 1].endRow + 1 : null;
}

/** A pending insert counts as a whole new process when it sits between processes. */
export function isProcessInsert(at, layout) {
  return blocksOf(layout).some((b) => b.startRow === at) || at === processesEnd(layout);
}

function place(order, ins) {
  const id = `n:${ins.uid}`;
  const k = order.indexOf(`b:${ins.at}`);
  return k === -1 ? [...order, id] : [...order.slice(0, k), id, ...order.slice(k)];
}

/** The current order: `order` (null = file order) brought up to date with the inserts. */
export function syncOrder(order, layout, inserts) {
  const wanted = inserts.filter((i) => isProcessInsert(i.at, layout));
  const ids = new Set(wanted.map((i) => `n:${i.uid}`));
  let out = order ? order.filter((id) => id.startsWith('b:') || ids.has(id)) : blocksOf(layout).map((b) => `b:${b.startRow}`);
  for (const ins of wanted) if (!out.includes(`n:${ins.uid}`)) out = place(out, ins);
  return out;
}

export function moveRelative(order, id, targetId, where) {
  if (id === targetId) return order;
  const rest = order.filter((x) => x !== id);
  const k = rest.indexOf(targetId) + (where === 'after' ? 1 : 0);
  return [...rest.slice(0, k), id, ...rest.slice(k)];
}

export function moveStep(order, id, dir) {
  const i = order.indexOf(id);
  const j = i + dir;
  if (i === -1 || j < 0 || j >= order.length) return order;
  const next = [...order];
  [next[i], next[j]] = [next[j], next[i]];
  return next;
}

export function isCustomOrder(order, layout, inserts) {
  return order.join() !== syncOrder(null, layout, inserts).join();
}

/** Start rows of processes that end up in a different place among the processes. */
export function movedBlocks(order, layout) {
  const now = order.filter((id) => id.startsWith('b:')).map((id) => Number(id.slice(2)));
  const before = blocksOf(layout).map((b) => b.startRow);
  return new Set(now.filter((start, i) => before[i] !== start));
}

/** What the Excel engine needs, or null when nothing was reordered. */
export function orderForApply(order, layout, inserts) {
  if (!isCustomOrder(order, layout, inserts)) return null;
  return order.map((id) =>
    id.startsWith('b:') ? { block: Number(id.slice(2)) } : { insert: inserts.findIndex((i) => `n:${i.uid}` === id) },
  );
}
