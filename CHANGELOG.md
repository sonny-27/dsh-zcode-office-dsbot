# Changelog

## 1.5.0 - 2027-01-01

- Adds DS Bot 0.5.0 (DSH 0.4.0-rc.1) support via native `dsBot.ui` manifest discovery (`/api/ui-plugins/manifest`) and exported ESM `apply(ctx)` entry, without monkeypatching DS Bot's frontend entry bundle on DS Bot 0.5+.
- Updates draft insertion to support DS Bot 0.5's `textarea[data-bt-composer-input]` composer alongside DS Bot 0.4's `textarea[data-composer-input]`, and supports DS Bot 0.5's multi-tab `rightPanel.previews` preview lookup.
- Expands `engines.dsh` and `@deepseek-ai/dsh-*` `peerDependencies` to include `^0.3.0-alpha.0 || ^0.4.0-rc.1` while retaining DS Bot 0.4.1 and DSH Web compatibility.

## 1.4.1 - 2026-12-06

- Fixes Office routes refusing browser requests with an empty 403 on DSH 0.2.2-rc.2 and later, where `connection.browserPeer` is reserved for in-process callers and no longer equals the Peer admitted for a page.
- Office routes now use the Peer the WebServer admits for the request; the route layout, JSON responses and client behavior are unchanged.
- Keeps DS Bot 0.4.1 compatible: carriers that pass no Peer to handlers still use the previous `connection.admit` + `browserPeer` check.
- Declares DSH `^0.2.3-alpha.3` in `engines.dsh`.

## 1.4.0 - 2026-11-28

- Adds Office Workbench to DS Bot 0.4.1 settings and its right workspace pane.
- Reuses the Office viewers and template library, with a current-chat draft action in the right pane.
- Applies host admission checks to Office routes and keeps the DSH client entry.
- Verifies the standalone Windows host with Magpie loaded alongside Office.

## 1.3.0 - 2026-11-07

First public distribution, derived from the locally developed Office workbench.

- Retains Word text/image/table feedback, Excel cell/range feedback, PPT shape feedback, template library and explicit-workspace session creation.
- Targets current official DSH interfaces: exact HTTP routes/method guards, Cordis-owned cleanup, scoped input binding, native append initialization, public mainView retention for current-session detection.
- Fixes routes surviving plugin unload, and avoids destructive flattening of rich drafts.
- Excludes all historical restricted/unverified skills/templates and vendored wheels. Adds four original minimal recipes and three generated fictional examples under Apache-2.0.
- Adds Chinese illustrated documentation, reproducible examples and isolated test scripts. See docs/COMPATIBILITY.md for the distinction between 0.2.1-rc.5 SDK execution and 0.2.2-rc.1 source-level review.
- Does not install itself into an existing DSH profile, migrate user data or change running tasks.
