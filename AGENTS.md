# AGENTS.md

Notes for agents (and humans) working on this repo. User-facing docs are in README.md.

## What this is

- `daemon/m365bar.py`: uv inline script that polls Microsoft Graph (delegated device-code
  auth) and writes `$XDG_RUNTIME_DIR/m365bar/state.json` (schema v2; see README).
- `plugins/steve.meetings`, `plugins/steve.teams-chat`: Omarchy shell (Quickshell/QML)
  bar widgets that read that file. All view logic lives in each `Model.js` so node can test it.

## Workflow

```bash
node tests/model.test.js          # model tests; keep them passing
python3 tests/demo-state.py incall # fake state: incall | soon | later | auth | empty
./install.sh                      # copies plugins into ~/.config/omarchy/plugins
omarchy restart shell             # REQUIRED after plugin changes (see gotchas)
```

Shell log (plugin `console.log` output lands here):
`quickshell log --pid $(pgrep -f 'quickshell -n -p /usr/share/omarchy/shell')`
or `/run/user/$UID/quickshell/by-pid/<pid>/log.log`.

## Gotchas (learned the hard way)

- **Hot reload is not enough.** The shell logs `Local plugin changed, reloading: <id>` but
  can keep running the old widget code. Always `omarchy restart shell` before judging a change.
- **Bar tooltips need `tooltipHovered`.** The host only shows a tooltip while
  `target.tooltipHovered === true`, and re-checks it. Call `bar.showTooltip` from
  `onTooltipHoveredChanged` (or `onEntered`), never from `onContainsMouseChanged`, where the
  binding may not have updated yet and the tooltip is silently dropped.
- **The bar tooltip is centred plain text** as wide as its longest line. The chat widget uses
  its own `PopupWindow` dropdown instead (anchored via `onAnchoring`, transparent until the
  popup's devicePixelRatio matches the bar's, `mask: Region {}` so it never takes input).
- **Untrusted text everywhere.** Meeting subjects and chat text come from other people.
  Keep every `Text` at `textFormat: Text.PlainText`; launch URLs only through
  `Util.execArgv([...])` after the host allowlist (`safeJoin`, the Teams chat regex), never
  through a shell string.
- **Every network call needs a timeout, MSAL's included.** MSAL has none by default; a
  token refresh caught by suspend hung the daemon for 13h on a dead socket (bar stuck on
  "sign-in needed" even after a fresh `m365bar login`). `HTTP_TIMEOUT` covers Graph and MSAL.
  A stuck daemon shows as no journal lines and one thread in `wait_woken`.
- **Don't drive the user's mouse/keyboard for UI tests**; they may be on a live call. Add
  temporary `console.log`, ask them to hover/click, then read the shell log.
- Commits to this public repo use the repo-local git identity (personal address). Never a
  work address, and keep tenant IDs, client IDs, names and chat content out of commits.

## Outstanding

- [ ] **Verify Teams web join on a real meeting.** Right-click join rewrites
      `teams.microsoft.com/l/meetup-join/…` to `teams.microsoft.com/_#/l/meetup-join/…`
      (`Model.teamsWebJoin`) and opens it with `omarchy-launch-webapp` to skip the
      "open the desktop app?" launcher. Unofficial route; untested as of 85d6667. If it
      lands on the launcher or errors, try in order:
      `https://teams.microsoft.com/v2/?meetingjoin=true#/l/meetup-join/…`, then the original
      link plus `&directDl=true&msLaunch=false&enableMobilePage=true&suppressPrompt=true`.
- [ ] Codex review of 85d6667 (chat dropdown, tooltip fix, Teams join). Earlier rounds
      reached APPROVE; this commit was not reviewed.
- [ ] Optional: give the meetings widget the same dropdown as chat (its tooltip is still the
      bar's centred plain text). Shared popup code could move into a small component.
- [ ] Optional: meetings tooltip hint says "Right: join"; say "join in Teams" for Teams links.
- [ ] Optional: Outlook calendar's own Join button still opens the launcher in a browser tab.
      A Brave redirect extension could apply the same `/_#/` rewrite; out of scope for the bar.
- [ ] Optional: report the hot-reload behaviour upstream (Omarchy shell) with a minimal repro.
- [ ] Untested: chat dropdown on a bottom bar (`bar.position === "bottom"` path).
      Vertical bars hide both widgets by design.
