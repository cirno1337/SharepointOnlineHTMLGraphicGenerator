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


## Lucide icons (v0.6, D-041)
Studio embeds static geometry for 80 icons copied from **lucide-static 1.87.0** (https://lucide.dev, https://github.com/lucide-icons/lucide) into `src/core/icons/lucide.generated.ts` by `scripts/make-icons.ts`. No Lucide code is bundled or loaded at runtime; an exported page contains only the SVG geometry of the icons it uses. Lucide is licensed under ISC. 24 of the included icons (arrow-right, arrow-up-right, chevron-right, chevron-down, external-link, link, download, upload, search, plus, check, x, minus, info, life-buoy, calendar, clock, target, database, lock, server, monitor, smartphone, code) are derived from the Feather project and are also covered by the MIT license below.

```text
ISC License

Copyright (c) 2026 Lucide Icons and Contributors

Permission to use, copy, modify, and/or distribute this software for any
purpose with or without fee is hereby granted, provided that the above
copyright notice and this permission notice appear in all copies.

THE SOFTWARE IS PROVIDED "AS IS" AND THE AUTHOR DISCLAIMS ALL WARRANTIES
WITH REGARD TO THIS SOFTWARE INCLUDING ALL IMPLIED WARRANTIES OF
MERCHANTABILITY AND FITNESS. IN NO EVENT SHALL THE AUTHOR BE LIABLE FOR
ANY SPECIAL, DIRECT, INDIRECT, OR CONSEQUENTIAL DAMAGES OR ANY DAMAGES
WHATSOEVER RESULTING FROM LOSS OF USE, DATA OR PROFITS, WHETHER IN AN
ACTION OF CONTRACT, NEGLIGENCE OR OTHER TORTIOUS ACTION, ARISING OUT OF
OR IN CONNECTION WITH THE USE OR PERFORMANCE OF THIS SOFTWARE.
```

```text
The MIT License (MIT) (for the icons listed above)

Copyright (c) 2013-present Cole Bemis

Permission is hereby granted, free of charge, to any person obtaining a copy
of this software and associated documentation files (the "Software"), to deal
in the Software without restriction, including without limitation the rights
to use, copy, modify, merge, publish, distribute, sublicense, and/or sell
copies of the Software, and to permit persons to whom the Software is
furnished to do so, subject to the following conditions:

The above copyright notice and this permission notice shall be included in all
copies or substantial portions of the Software.

THE SOFTWARE IS PROVIDED "AS IS", WITHOUT WARRANTY OF ANY KIND, EXPRESS OR
IMPLIED, INCLUDING BUT NOT LIMITED TO THE WARRANTIES OF MERCHANTABILITY,
FITNESS FOR A PARTICULAR PURPOSE AND NONINFRINGEMENT. IN NO EVENT SHALL THE
AUTHORS OR COPYRIGHT HOLDERS BE LIABLE FOR ANY CLAIM, DAMAGES OR OTHER
LIABILITY, WHETHER IN AN ACTION OF CONTRACT, TORT OR OTHERWISE, ARISING FROM,
OUT OF OR IN CONNECTION WITH THE SOFTWARE OR THE USE OR OTHER DEALINGS IN THE
SOFTWARE.
```
