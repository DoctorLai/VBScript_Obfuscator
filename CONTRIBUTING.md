# Contributing

Use Git and Node.js 22.13 or later within the 22.x series. If you use `nvm`, run `nvm install` and `nvm use` in the repository root.

```sh
npm ci
npm run check
```

| Command            | What it checks or produces                                                                                    |
| ------------------ | ------------------------------------------------------------------------------------------------------------- |
| `npm run format`   | Formats supported project files with Prettier.                                                                |
| `npm run lint`     | Checks JavaScript with ESLint.                                                                                |
| `npm run test`     | Runs the documentation build tests.                                                                           |
| `npm run coverage` | Runs the tests and requires at least 80% line, statement, function, and branch coverage for the site builder. |
| `npm run build`    | Writes the site to `dist/` with the commit date and hash. Open `dist/index.html` to preview it.               |
| `npm run check`    | Checks formatting, runs ESLint and the coverage-gated tests, and builds the site.                             |

`npm run ci` is an alias for `npm run check`. The coverage report measures the JavaScript site builder, not VBScript. To check the VBScript programs, run the Windows smoke tests with PowerShell 7 and Windows Script Host:

```powershell
pwsh -File tests/smoke.ps1
```

The smoke test checks a classic ASCII round-trip, rejection of malformed wrappers without partial output, and the payloads emitted by the ROT47 and Base64 encoders. For changes that affect generated scripts, also verify the generated output on Windows and note what you tested in the pull request.

CI posts coverage comments on same-repository pull requests when it has write access. Fork and Dependabot PRs can read the report in the run summary. The workflow does not upload coverage artifacts.

## Maintainer setup

Select **GitHub Actions** as the source under **Settings > Pages > Build and deployment**. The deployment workflow publishes the documentation on pushes to `main`. The language badge workflow publishes only its JSON to the `badges` branch, which must allow writes by GitHub Actions. Its weekly schedule picks up language stats that GitHub did not refresh before the push run.

The site loads the shared [Google Analytics tag](https://doctorlai.github.io/ga.js). AdSense is enabled by default for `ca-pub-5311181282559050`. To omit ads, set `ADSENSE_ENABLED` to `false`. To change publishers, set `ADSENSE_CLIENT_ID` to `ca-pub-` followed by 16 digits. Set these as environment variables for `npm run build` or as repository variables under **Settings > Secrets and variables > Actions > Variables** and rerun the Pages deployment. Disabling ads leaves Analytics enabled.
