# Marketplace publishing runbook

The tag workflow builds and verifies the Windows and Linux VSIX packages. Marketplace publication requires a separately approved publishing job and publisher policy.

## One-time setup

1. Create or confirm the Marketplace publisher ID `steph-tools`.
2. Confirm that extension name `excel-ai-vba-studio` and display name `Excel AI & VBA Studio` are available.
3. Create the public source repository.
4. Add its `repository`, `homepage`, and `bugs` URLs to `package.json`.
5. Configure a private security contact and public support destination.
6. Protect release tags and require review for workflow changes. Use a protected GitHub environment with deployment reviewers for Marketplace publishing.
7. In the Marketplace publisher management portal, create a Trusted Publishing policy for `StephaneSGL/excel-ai-vba-studio`, the exact workflow filename containing the publishing job, and its GitHub environment.
8. Pin a compatible version of `@vscode/vsce` (4.0.0 or later) and Node.js 22 or later. Grant `id-token: write` only to the publishing job. The job publishes the already verified packages using `vsce publish --oidc`.

See the [VS Code Trusted Publishing documentation](https://code.visualstudio.com/api/working-with-extensions/publishing-extension#publish-with-github-actions-and-trusted-publishing). GitHub Actions exchanges its OIDC token directly with Marketplace. Store no PAT in the repository.

## Release

1. Start from a clean, reviewed default branch.
2. Run `npm ci`.
3. Run `npm run release:prepare -- 0.1.1` with the intended semantic version.
4. Update `CHANGELOG.md` and review privacy/notices.
5. Confirm that `LICENSE`, `LICENSING.md`, the `LICENSES` directory, and all
   third-party notices match the files included in the VSIX.
6. Run `npm run validate`.
7. Commit the version and lockfile.
8. Create an annotated tag whose value exactly matches `v` plus `package.json` version:

   ```text
   git tag -a v0.1.1 -m "Excel AI & VBA Studio 0.1.1"
   git push origin main v0.1.1
   ```

9. GitHub Actions validates, rebuilds the native helper, packages separately for `win32-x64` and `linux-x64`, and uploads the platform VSIX files as 30-day workflow artifacts. The Linux package excludes all `scripts/` and `bin/` payloads; its spreadsheet editor does not use Excel COM or PowerShell.
10. After the tagged workflow succeeds, download those exact artifacts, verify their SHA-256 hashes, and attach both VSIX files to a GitHub Release for the same tag.

If the tag and manifest version differ, packaging stops before the VSIX is created.

Automatic Marketplace publication remains disabled pending the publisher policy and publishing job. After an approved publication, verify the publisher, version and both platform-specific packages listed by Marketplace against the release artifacts.

Before release, run the installed-VSIX extension-host tests on Linux and Windows. They use temporary profiles and synthetic workbooks. A passing portable smoke test does not qualify COM/VBA operations: those require a separate controlled Windows machine with Excel Desktop installed and the native integration tests enabled. A skipped Excel integration test is not a successful Excel integration test.

## Preview channel

The initial Marketplace listing uses `"preview": true`. It is a Preview-labelled regular Marketplace release, not a separate VS Code pre-release channel. If a pre-release channel is introduced later, use distinct `major.minor.patch` versions and the `--pre-release` flag according to VS Code Marketplace rules.
