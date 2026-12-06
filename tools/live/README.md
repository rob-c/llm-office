# Live macOS Accessibility & WebKit Testing Tools

Native macOS test harness for verifying `llm-office` end-to-end against:

1. **Local config & sideload state** (`~/.llm-office/config.json`, `~/.llm-office/sideload.json`, Office WebKit LocalStorage containers, and live server health).
2. **Real macOS WebKit (`WKWebView`)** (`wk.swift`) — the exact engine macOS Office embeds — verifying CSP, zero runtime errors, Network Guard containment, landing-page Office redirect (`index.html` → `taskpane.html`), and live server requests.
3. **Live Microsoft Office apps via macOS Accessibility** (`ax.swift`, `pane.sh`, `pane.applescript`, `click.jxa`) — driving Excel, Word, PowerPoint, and Outlook task panes on blank scratch documents using your pre-configured model server.
4. **Independent Ground-Truth Verification** (`office-inspect.mjs` + `realistic-scenarios.mjs`) — inspecting actual Excel/Word/PowerPoint document objects via AppleScript (`splitRow`/`splitColumn`, `formatConditions`, Word `comment.scope`, `revisions`, raw-byte `\n` check, PowerPoint shape geometry overlaps), expanding **both** `Thought` and `Office actions` disclosures, and scanning Office's native `Diagnostics` logs.

## Prerequisites

- macOS with Xcode Command Line Tools (`swiftc`).
- Accessibility permission granted to your terminal / runner in **System Settings → Privacy & Security → Accessibility**.
- Configured `~/.llm-office/config.json` (via `npm run config -- show`) and sideloaded manifests (`npm run sideload -- status`).

Compiled Swift helpers (`ax`, `wk`) are cached under `${TMPDIR:-/tmp}/llm-office-live/` so zero binaries are created inside this repository.

## Quick start

```bash
# Run everything (config audit + real WebKit + live Office Accessibility)
node tools/live/run-live.mjs

# Run individual suites
node tools/live/run-live.mjs --only config
node tools/live/run-live.mjs --only webkit
node tools/live/run-live.mjs --only office
node tools/live/run-live.mjs --only office --hosts powerpoint,word,excel,outlook

# Run realistic multi-turn ground-truth scenarios (verifies real Office objects via AppleScript)
node tools/live/realistic-scenarios.mjs
node tools/live/realistic-scenarios.mjs --hosts excel,word

# Drive a single Office task pane directly
tools/live/pane.sh trusted
tools/live/pane.sh windows powerpoint
tools/live/pane.sh open powerpoint
tools/live/pane.sh read powerpoint
tools/live/pane.sh trace powerpoint     # expands BOTH Thought & Office actions, then reads pane
tools/live/pane.sh inspect excel        # independent AppleScript ground-truth JSON
tools/live/pane.sh logs word 40         # scan Microsoft Word Diagnostics log for add-in errors
tools/live/pane.sh mode powerpoint Review
tools/live/pane.sh ask powerpoint "Give me a one-sentence snapshot of this deck."
```

## Testing an unreleased local build live in Office

To test local edits before publishing to GitHub Pages:

```bash
npm run build -- --pages https://127.0.0.1:8443/
npm run serve -- --port 8443 --tls   # serves dist/ locally over HTTPS
# Sideload the local manifest, reload the task pane, then run realistic-scenarios.mjs
```

## Safety

- Secrets from `~/.llm-office/config.json` (API keys, passwords, custom auth headers) are **never printed or logged**.
- Live Office suites create blank scratch documents (`new-doc`) and close them without saving (`close-doc`) unless `--use-open` or `--keep-docs` is passed.
- Outlook is tested **read-only** only — no messages are modified or sent.
