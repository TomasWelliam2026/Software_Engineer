---
name: release-build
description: Build and update this project's production release artifacts (operator app exe, server package, extension zip). Use whenever asked to "build release", "build production", "rebuild artifacts", or after merging changes that should ship. Every session must know the production exe naming rule below.
---

# Release build

## Rule (always applies)

When the operator app is built for production, the artifact is named **TopHandler** and
lives at `D:\mydata\workspace\production\TopHandler\TopHandler.exe` (inside a
`D:\mydata\workspace\production\TopHandler\` folder, outside this project directory). This
comes from `productName`/`artifactName` in `operator-shell/package.json`'s `build` config.
Do not rename it back to "Safe Job" or place it anywhere else.

All three release artifacts (operator exe, server package, extension zip) ship together
in that same `D:\mydata\workspace\production\TopHandler\` folder — not loose directly in
`D:\mydata\workspace\production\` (which also holds other, unrelated projects — this
subfolder keeps the build output separate from those), not loose in `release/`, and no
longer in `release/TopHandler/` (that was the old build destination; it stays in this
repo's history but is no longer where new builds go).

`D:\mydata\workspace\production\TopHandler\` is outside this project's git repo, so
artifacts copied there are not committed — only the source changes that produced them are
(in this repo, as usual).

Note: an unrelated clone of a different repo (`TomasWelliam2026/TopHandler`) previously
sat at `release/TopHandler/` and was moved to `TopHandler-repo/` at the project root. Not
relevant to the current build destination, but don't confuse the two if you see it.

## Steps

1. **Operator app (exe)**
   ```
   cd operator-shell
   npm run dist
   ```
   Produces `operator-shell/dist/TopHandler.exe`. Copy it to
   `D:\mydata\workspace\production\TopHandler\TopHandler.exe`.

2. **Server package (zip + tar.gz)**
   ```
   cd server
   npm run package
   ```
   Produces `dist/call-bridge-server.zip` and `dist/call-bridge-server.tar.gz`. Copy both
   into `D:\mydata\workspace\production\TopHandler\`.

3. **Extension zip**
   ```
   powershell -ExecutionPolicy Bypass -File tools/package-extension.ps1
   ```
   Produces `dist/teams-call-answerer-extension.zip` (no token). Copy it into
   `D:\mydata\workspace\production\TopHandler\`.

4. Commit the changed files under `dist/` and `operator-shell/dist/win-unpacked/...` in
   this repo (these are tracked despite being build output — see prior release commits for
   the pattern), with a message summarizing what source changes are included. Nothing under
   `D:\mydata\workspace\production\TopHandler\` itself is committed (it's outside this repo).
