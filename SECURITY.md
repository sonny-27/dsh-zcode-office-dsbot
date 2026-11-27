# Security

Only open files you trust. The integration validates paths, sizes, formats, OPC types and many external-reference cases; those checks do not turn document parsers or LibreOffice into a sandbox. Keep the external runtimes updated. No antivirus, macro isolation or perfect hostile-file protection is promised.

The host routes can inspect local paths and mutate the user's template library. They are intended for authenticated, trusted local DSH use. Do not publish the DSH port to untrusted networks or run behind a proxy that strips origin/authentication protections. On DS Bot 0.4.1, Office routes require the host’s authenticated browser session. Browser uploads also check same-origin metadata. Agent mutations use the host sandbox/approval path; UI import is a deliberate local user action, not an agent permission grant.

Feedback includes source hashes and selected content in a draft. Review it before sending to any provider. Template import preserves bytes, including hidden data or identifying properties. An import action is not sanitization. Do not commit user templates, private workspaces, API keys, sessions, logs or .dsh snapshots to this repository.

Report security issues without uploading real confidential documents. Share a minimal fictional reproduction and exact versions; avoid publishing an exploit or sensitive production file in an ordinary issue. This project currently has no private security-response service or guaranteed response time.
