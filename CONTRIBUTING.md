# Contributing

## Setup

```sh
bun install          # Bun ≥ 1.2
bun run typecheck
bun run test         # core + charts + shapes
bun run test:parity  # parity-analyze's own tests
bun run docs:dev     # playground site
```

## Source manifest vs published manifest

In the repo every package's `main` / `types` / `exports` point at
`src/*.ts`: bun, tsx, vitest, vitepress and tsc read the TypeScript source,
and nothing needs to be built for tests, the docs site or scripts. The
`dist/` mapping lives in `publishConfig`. Packing (`bun pm pack`,
`bun publish`, `npm pack`, `npm publish`) runs the package's `prepack`:
build `dist/`, then `scripts/pack-manifest.mjs swap`, which

- hoists `publishConfig.{exports,main,module,types}` to the top level,
- rewrites `workspace:^` to the real version (`^0.1.0`),
- keeps the source manifest in `.package.json.pack-backup`;

`postpack` puts the source manifest back. Both bun and npm re-read the
manifest after `prepack`, so the tarball (and the registry metadata) only
ever reference `dist/`. If a pack is interrupted, `package.json` stays in its
published form — `git checkout packages/<name>/package.json`, or any later
`prepack`, restores it.

## Developing against a local checkout (`file:`)

A project can use a checkout of this repo before (or instead of) the npm
packages; it reads `src/` and needs no build of office-graphics:

```jsonc
// package.json of the consuming project
{
  "dependencies": {
    "@office-graphics/core": "file:../office-graphics/packages/core",
    "@office-graphics/charts": "file:../office-graphics/packages/charts",
    "@office-graphics/shapes": "file:../office-graphics/packages/shapes"
  },
  // bun: resolve the packages' own `workspace:` dependencies
  "overrides": {
    "@office-graphics/core": "file:../office-graphics/packages/core",
    "@office-graphics/parity-analyze": "file:../office-graphics/packages/parity-analyze"
  }
}
```

- `bun run`, vitest and `tsc --noEmit` (`moduleResolution` `bundler` or
  `nodenext`) work as is — no `--conditions`, `resolve.conditions` or
  `customConditions` needed.
- bun copies `file:` directories: run `bun install` again after pulling
  office-graphics.
- tsc type-checks the packages' `.ts` source (it is not a `.d.ts`), so the
  consumer's compiler options must accept it (`strict` is fine).
- Switching to npm later: replace the `file:` ranges with `^0.1.0` and drop
  the `overrides`.

## Tests

- Unit tests live in `packages/*/tests/*.test.ts`.
- Golden corpora: `packages/charts/tests/cases/` and
  `packages/shapes/tests/cases/` — `input.json` → `expected.svg` (+ PNG for
  charts). Regenerate with `bun run test:cases:update` /
  `bun run test:shapes:cases:update` and review the diff.
- PowerPoint references (`reference.png`, `reference.json`) come from real
  PowerPoint exports; the scripts that make them need PowerPoint on macOS
  (see `CLAUDE.md`).
- Test data must be synthetic — the repository is public.

Record design decisions in `DECISIONS.md` (newest first) and spec coverage in
`SPEC-COVERAGE.md`.

## Commits

One logical change per commit, conventional prefixes (`feat(charts): …`,
`fix(shapes): …`, `docs: …`, `chore: …`).

## Releasing

`@office-graphics/core`, `@office-graphics/charts` and
`@office-graphics/shapes` are versioned together (same version number);
`parity-analyze` and `docs` are private.

1. Bump `version` in the three `packages/*/package.json` and move the
   `CHANGELOG.md` entries from "unreleased" to the version and date.
2. Verify:

   ```sh
   bun install --frozen-lockfile
   bun run typecheck && bun run test && bun run docs:build
   bun run build
   for p in core charts shapes; do (cd packages/$p && bun pm pack --dry-run); done
   ```

   Each tarball must hold only `dist/`, `README.md`, `LICENSE`,
   `CHANGELOG.md` and `package.json`.
3. Publish in dependency order (core → charts → shapes). `bun publish` and
   `npm publish` both go through `prepack`, so either produces a `dist/`
   manifest with real versions:

   ```sh
   for p in core charts shapes; do (cd packages/$p && bun publish --access public); done
   ```

4. Tag the release (`v<version>`) and push the tag.
