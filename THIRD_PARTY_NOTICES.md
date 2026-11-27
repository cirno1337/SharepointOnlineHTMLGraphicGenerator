# Third-party notices

Studio's runtime dependencies are `exceljs`, `react`, `react-dom` and `zod`, plus build and test tooling (Vite, Vitest, Playwright, TypeScript, ESLint, tsx, jsdom). Their licenses are in `node_modules/<package>/LICENSE`; run `npm ls` for the exact versions.

## Not bundled
- **CLI for Microsoft 365** (`@pnp/cli-microsoft365`, binary `m365`), MIT license, https://github.com/pnp/cli-microsoft365. Studio's optional discovery connector calls a CLI **installed and signed in by the user**. Studio does not bundle, redistribute or modify it and adds no dependency on it. If it were ever redistributed, its license notice and its own dependencies' licenses would have to be reviewed first.
- No browser extension is shipped. The Browser Bridge manifest in `docs/connectors/` is a draft.
- Microsoft documentation is cited by URL in `docs/research/` and is not copied.


## Browser Bridge extension (M4)
No new third-party dependency. The extension bundles `zod` (MIT, already a Studio dependency) and the Studio code under `src/core/bridge`, `src/core/sharepoint` and `src/core/connectors/types.ts` through Vite. No `@types/chrome` package is used (a minimal local declaration file).


## axe-core (tests only, M5)
`axe-core` (MPL-2.0) is used by the Playwright accessibility test. It is already in the dependency tree through `eslint-plugin-jsx-a11y`; it is not bundled into Studio or any export.
