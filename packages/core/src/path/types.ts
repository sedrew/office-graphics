/**
 * path/types.ts — the shared path contract.
 *
 * `PathCmd` is currently defined in `geometry/types.ts` (that is where the
 * verbatim move from `charts` left it — see DECISIONS 003). It is re-exported
 * here so new code can import it from the layer it belongs to.
 */
export type { PathCmd, Pt, Box } from '../geometry/types.js'
