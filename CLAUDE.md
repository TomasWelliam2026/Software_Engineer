# Project rules

- **Production build naming:** when the operator app (the Electron shell in `operator-shell/`) is built for production, the artifact is named **TopHandler** and lives at `release/TopHandler/TopHandler.exe` (the built exe inside a `release/TopHandler/` folder). This is set via `productName`/`artifactName` in `operator-shell/package.json`'s `build` config — do not rename it back to "Safe Job" or place it anywhere else.
- **All three release artifacts ship together:** the operator exe, the server package (`call-bridge-server.zip`/`.tar.gz`), and the extension zip (`teams-call-answerer-extension.zip`) all live in `release/TopHandler/`, not loose in `release/` directly. See the `release-build` skill for the full build/release steps.
