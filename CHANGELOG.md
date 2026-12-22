# Changelog

## Unreleased

- Added a sitemap to the documentation site.
- Explained advertising cookies and how to opt out in the privacy notice.
- Folded the activity and language badges in the README.
- Added keywords, a longer description, a canonical URL, and Open Graph tags to the documentation page.
- Replaced the DeepWiki badge, which no longer loads, with a text link.
- Linked the online obfuscator from the README and documentation site, with notes that it sends source to a web API and that the classic decoder rejects its output.
- Replaced `Eval` in the classic decoder with a text parser. It accepts the optional English CScript banner but rejects arbitrary expressions and extra content. Unreadable or invalid files now produce a nonzero exit code.
- Changed the project license to MIT.
- Fixed the Windows smoke test so it captures the CLI's console output.
- Added a GitHub Pages tutorial with the deployed commit date and hash.
- Added the shared Google Analytics tag and configurable AdSense to the documentation site.
- Added CI for formatting, linting, documentation build coverage, and Windows VBScript smoke tests.
- Documented the wrapper formats, the classic decoder's limits, and how to contribute or get help.

The command names and output for supported wrappers are unchanged.
