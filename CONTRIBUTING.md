# Contributing

## Setup

```sh
bun install          # Bun ≥ 1.2
bun run typecheck
bun run test         # core + charts + shapes
bun run test:parity  # parity-analyze's own tests
bun run docs:dev     # playground site
```

The workspace packages resolve to `src/` inside the repo through the
`@office-graphics/source` export condition (tsc: `customConditions` in
`tsconfig.base.json`; vitest / vitepress: `source-conditions.ts`; bun / tsx:
`--conditions=@office-graphics/source`). Nothing needs to be built to run the
tests or the docs site.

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
3. Publish in dependency order with **`bun publish`** — it rewrites the
   `workspace:^` dependency on core to `^<version>`; plain `npm publish`
   does not and would ship an uninstallable manifest:

   ```sh
   for p in core charts shapes; do (cd packages/$p && bun publish --access public); done
   ```

4. Tag the release (`v<version>`) and push the tag.
