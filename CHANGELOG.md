# Changelog

## 1.3.0 - 2026-11-07

First public distribution, derived from the locally developed Office workbench.

- Retains Word text/image/table feedback, Excel cell/range feedback, PPT shape feedback, template library and explicit-workspace session creation.
- Targets current official DSH interfaces: exact HTTP routes/method guards, Cordis-owned cleanup, scoped input binding, native append initialization, public mainView retention for current-session detection.
- Fixes routes surviving plugin unload, and avoids destructive flattening of rich drafts.
- Excludes all historical restricted/unverified skills/templates and vendored wheels. Adds four original minimal recipes and three generated fictional examples under Apache-2.0.
- Adds Chinese illustrated documentation, reproducible examples and isolated test scripts. See docs/COMPATIBILITY.md for the distinction between 0.2.1-rc.5 SDK execution and 0.2.2-rc.1 source-level review.
- Does not install itself into an existing DSH profile, migrate user data or change running tasks.
