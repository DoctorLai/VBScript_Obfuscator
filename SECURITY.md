# Security

The wrappers are reversible and should not be used to protect secrets. The classic decoder parses the wrapper as data without executing it. Inspect recovered text in an editor and run only scripts you trust. Older versions of the decoder used `Eval` and should not be used with untrusted input.

Report suspected vulnerabilities through [private vulnerability reporting](https://github.com/DoctorLai/VBScript_Obfuscator/security/advisories/new) if available. If it is disabled, contact the maintainer privately before sharing details. Do not post exploit details, credentials, or private scripts in a public issue.

Include the affected script, commit hash, Windows version, and a minimal sanitized description. The current `main` branch is the target for fixes; there are no maintained release branches.
