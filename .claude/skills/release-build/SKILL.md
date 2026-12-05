---
name: release-build
description: Build and update this project's production release artifacts (operator app exe, server package, extension zip). Use whenever asked to "build release", "build production", "rebuild artifacts", or after merging changes that should ship. Every session must know the production exe naming rule below.
---

# Release build

## Rule (always applies)

When the operator app is built for production, the artifact is named **TopHandler** and
lives at `release/TopHandler/TopHandler.exe` (inside a `release/TopHandler/` folder). This
comes from `productName`/`artifactName` in `operator-shell/package.json`'s `build` config.
Do not rename it back to "Safe Job" or place it anywhere else.

Note: an unrelated clone of a different repo (`TomasWelliam2026/TopHandler`) previously
sat at this same path and was moved to `TopHandler-repo/` at the project root to free up
`release/TopHandler/` for the build output. Don't confuse the two.

## Steps

1. **Operator app (exe)**
   ```
   cd operator-shell
   npm run dist
   ```
   Produces `operator-shell/dist/TopHandler.exe`. Copy it to `release/TopHandler/TopHandler.exe`.

2. **Server package (zip + tar.gz)**
   ```
   cd server
   npm run package
   ```
   Produces `dist/call-bridge-server.zip` and `dist/call-bridge-server.tar.gz`. Copy both
   into `release/`.

3. **Extension zip**
   ```
   powershell -ExecutionPolicy Bypass -File tools/package-extension.ps1
   ```
   Produces `dist/teams-call-answerer-extension.zip` (no token). Copy it into `release/`.

4. Commit the changed files under `dist/`, `operator-shell/dist/win-unpacked/...`, and
   `release/` together (these are tracked despite being build output — see prior release
   commits for the pattern), with a message summarizing what source changes are included.
