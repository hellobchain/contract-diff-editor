/**
 * Normalizes a diff result for host-side consumption: the engine returns `leftToRight` /
 * `rightToLeft` as Maps, but embed consumers expect plain objects they can iterate and pass
 * around (e.g. into Vue reactivity). Returns null when there is no diff yet.
 */
export function toPlainDiffState(result) {
  if (!result) return null;
  return {
    chunks: result.chunks,
    groups: result.groups,
    leftToRight: Object.fromEntries(result.leftToRight),
    rightToLeft: Object.fromEntries(result.rightToLeft),
    stats: result.stats,
  };
}
