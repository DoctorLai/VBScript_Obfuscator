# VBScript Obfuscator

[![CI](https://github.com/DoctorLai/VBScript_Obfuscator/actions/workflows/ci.yml/badge.svg?branch=main)](https://github.com/DoctorLai/VBScript_Obfuscator/actions/workflows/ci.yml)
[![Docs deployment](https://github.com/DoctorLai/VBScript_Obfuscator/actions/workflows/deploy.yaml/badge.svg?branch=main)](https://github.com/DoctorLai/VBScript_Obfuscator/actions/workflows/deploy.yaml)
[![License](https://img.shields.io/github/license/DoctorLai/VBScript_Obfuscator)](LICENSE)
[![Node.js for development](https://img.shields.io/badge/Node.js-22.x-339933)](.nvmrc)
[![Code style: Prettier](https://img.shields.io/badge/code_style-Prettier-F7B93E)](CONTRIBUTING.md)
[![PRs welcome](https://img.shields.io/badge/PRs-welcome-brightgreen)](CONTRIBUTING.md)
[![Privacy](https://img.shields.io/badge/privacy-policy-blue)](PRIVACY.md)

<details>
<summary>Repository activity and languages</summary>

[![Stars](https://img.shields.io/github/stars/DoctorLai/VBScript_Obfuscator)](https://github.com/DoctorLai/VBScript_Obfuscator/stargazers)
[![Watchers](https://img.shields.io/github/watchers/DoctorLai/VBScript_Obfuscator)](https://github.com/DoctorLai/VBScript_Obfuscator/watchers)
[![Forks](https://img.shields.io/github/forks/DoctorLai/VBScript_Obfuscator)](https://github.com/DoctorLai/VBScript_Obfuscator/forks)
[![Open issues](https://img.shields.io/github/issues/DoctorLai/VBScript_Obfuscator)](https://github.com/DoctorLai/VBScript_Obfuscator/issues)
[![Open pull requests](https://img.shields.io/github/issues-pr/DoctorLai/VBScript_Obfuscator)](https://github.com/DoctorLai/VBScript_Obfuscator/pulls)
[![Last commit](https://img.shields.io/github/last-commit/DoctorLai/VBScript_Obfuscator/main)](https://github.com/DoctorLai/VBScript_Obfuscator/commits/main)
[![Monthly commit activity](https://img.shields.io/github/commit-activity/m/DoctorLai/VBScript_Obfuscator)](https://github.com/DoctorLai/VBScript_Obfuscator/graphs/commit-activity)
[![Repository size](https://img.shields.io/github/repo-size/DoctorLai/VBScript_Obfuscator)](https://github.com/DoctorLai/VBScript_Obfuscator)
[![Top language](https://img.shields.io/github/languages/top/DoctorLai/VBScript_Obfuscator)](https://github.com/DoctorLai/VBScript_Obfuscator)
[![JavaScript percentage](https://img.shields.io/endpoint?url=https%3A%2F%2Fraw.githubusercontent.com%2FDoctorLai%2FVBScript_Obfuscator%2Fbadges%2Fjavascript.json)](https://github.com/DoctorLai/VBScript_Obfuscator/actions/workflows/badges.yml)

</details>

Windows command-line scripts that wrap VBScript in a reversible format. Obfuscation does not encrypt the source. Node.js is only needed for development and the documentation build.

[Documentation site](https://doctorlai.github.io/VBScript_Obfuscator/) · [Download source ZIP](https://github.com/DoctorLai/VBScript_Obfuscator/archive/refs/heads/main.zip) · [Online obfuscator](https://isvbscriptdead.com/vbs-obfuscator/) · [Ask DeepWiki](https://deepwiki.com/DoctorLai/VBScript_Obfuscator)

## Quick start

Extract the source ZIP and open Windows Command Prompt (`cmd.exe`) in that folder. Windows Script Host and the VBScript component must be available. Save `WScript.Echo "Hello from VBScript"` as `sample.vbs`, then run:

```bat
cscript.exe //nologo vbs_obfuscator.vbs sample.vbs > sample.wrapped.vbs
cscript.exe //nologo vbs_defuscator.vbs sample.wrapped.vbs > sample.recovered.txt
```

Open `sample.recovered.txt` in a text editor to inspect the recovered source. The classic wrapper and decoder may add trailing line breaks. Always redirect to a different file from the input; Command Prompt truncates the output file before the command reads the input.

The decoder accepts one line of classic wrapper text per file, optionally preceded by the standard English CScript banner. Character values must be integers from 0 to 255. Invalid or unsupported input produces a diagnostic on standard error and a nonzero exit code.

The decoder restores `Eval` calls in the original source as text. It no longer evaluates arbitrary expressions in the wrapper itself. **Decoding does not make the recovered script safe to run.**

## Available formats and limitations

| Script                                                   | Behavior                                                                                                                     |
| -------------------------------------------------------- | ---------------------------------------------------------------------------------------------------------------------------- |
| [`vbs_obfuscator.vbs`](vbs_obfuscator.vbs)               | Classic wrapper. Use this format with the companion decoder.                                                                 |
| [`vbs_defuscator.vbs`](vbs_defuscator.vbs)               | Recovers source from a classic wrapper. It does not decode ROT47 or Base64 wrappers.                                         |
| [`vbs_rot47_obfuscator.vbs`](vbs_rot47_obfuscator.vbs)   | ROT47 wrapper. Some inputs can produce quote characters or line breaks that are not escaped in the generated string literal. |
| [`vbs_obfuscator_base64.vbs`](vbs_obfuscator_base64.vbs) | Base64 wrapper. Running generated output requires the `Msxml2.DOMDocument` and `ADODB.Stream` COM components.                |

The [online obfuscator](https://isvbscriptdead.com/vbs-obfuscator/) sends your source to a web API as you type. Its output is a variant of the classic wrapper that `vbs_defuscator.vbs` rejects.

Start with short ASCII files. Keep the original source and verify any generated script on the Windows systems where you intend to run it.

## Project resources

- [Contributing](CONTRIBUTING.md) and [changelog](CHANGELOG.md)
- [Support](SUPPORT.md), [security reporting](SECURITY.md), and [privacy](PRIVACY.md)
- [MIT license](LICENSE)

Original author: [@justyy](https://steemit.com/@justyy).
