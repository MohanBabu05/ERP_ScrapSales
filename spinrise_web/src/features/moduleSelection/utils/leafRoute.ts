// Separator renderMenuTree uses to make a menu key unique when several leaves
// share one route ("/gms/reports::34"). Kept in its own file because
// renderMenuTree.tsx may only export components (react-refresh).
export const LEAF_KEY_SEPARATOR = '::'

// The route behind a menu key, with any uniqueness suffix removed.
export function leafRoute(key: string): string {
  const i = key.indexOf(LEAF_KEY_SEPARATOR)
  return i === -1 ? key : key.slice(0, i)
}
