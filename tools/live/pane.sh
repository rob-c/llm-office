#!/usr/bin/env bash
# Live macOS Accessibility wrapper for the llm-office task pane in Excel, Word,
# PowerPoint, and Outlook.
#
# Compiles ax.swift on demand into $TMPDIR/llm-office-live/ax so zero binaries
# are written inside the git repository.
#
# Usage:
#   pane.sh trusted
#   pane.sh windows   <app>
#   pane.sh new-doc   <app>
#   pane.sh close-doc <app> [title]
#   pane.sh open      <app> [window]
#   pane.sh close     <app> [window]
#   pane.sh reload    <app> [window]
#   pane.sh read      <app> [window]
#   pane.sh tree      <app> [window]
#   pane.sh press     <app> <label> [window]
#   pane.sh type      <app> <text> [window] [field-hint]
#   pane.sh ask       <app> <prompt> [window]
#   pane.sh wait      <app> [window] [timeout-sec]
#   pane.sh mode      <app> <Read|Review|Append|Auto> [window]
#   pane.sh confirm   <app> [window]   # types DELETE and clicks Apply
#   pane.sh trace     <app> [window]   # expands Thought & Office actions, then reads pane
#   pane.sh inspect   <app> [window]   # independent AppleScript ground-truth document JSON
#   pane.sh logs      <app> [lines]    # scan Office Diagnostics log for add-in ErrorCode/HResult

set -euo pipefail

DIR="$(cd "$(dirname "$0")" && pwd)"
CACHE_DIR="${TMPDIR:-/tmp}/llm-office-live"
AX_SRC="$DIR/ax.swift"
AX_BIN="$CACHE_DIR/ax"
AS_SCRIPT="$DIR/pane.applescript"
CLICK_JXA="$DIR/click.jxa"

ensure_ax() {
  mkdir -p "$CACHE_DIR"
  if [[ ! -x "$AX_BIN" || "$AX_SRC" -nt "$AX_BIN" ]]; then
    swiftc -O "$AX_SRC" -o "$AX_BIN"
  fi
}

is_streaming() {
  local text="$1"
  # Stop waiting if a Plan gate ([Run it]) or Ask card is paused waiting for human input.
  if printf '%s\n' "$text" | grep -qE '^\[Run it\]$'; then
    return 1
  fi
  if printf '%s\n' "$text" | grep -qE '^\[Stop\]$|^\[Send\] \(disabled\)$|^Thinking…|^Model is thinking…|^Step [0-9]+|^Applying…'; then
    return 0
  fi
  # Guard against partial AX reads mid-repaint: an idle pane always exposes [Send].
  if ! printf '%s\n' "$text" | grep -qE '^\[Send\]$'; then
    return 0
  fi
  return 1
}

cmd="${1:-help}"
shift || true

case "$cmd" in
  trusted)
    ensure_ax
    "$AX_BIN" trusted
    ;;

  windows|read|tree|dump-ax|press|click-control|expand|type|key|scroll|win-frame|locate|poke)
    ensure_ax
    "$AX_BIN" "$cmd" "$@"
    ;;

  activity)
    ensure_ax
    app="${1:?missing app}"
    win="${2:-}"
    "$AX_BIN" expand "$app" "office action" "$win" >/dev/null 2>&1 || true
    sleep 0.25
    "$AX_BIN" read "$app" "$win"
    ;;

  trace)
    ensure_ax
    app="${1:?missing app}"
    win="${2:-}"
    "$AX_BIN" expand "$app" "thought" "$win" >/dev/null 2>&1 || true
    "$AX_BIN" expand "$app" "office action" "$win" >/dev/null 2>&1 || true
    sleep 0.3
    "$AX_BIN" read "$app" "$win"
    ;;

  inspect)
    app="${1:?missing app}"
    win="${2:-}"
    node "$DIR/office-inspect.mjs" "$app" "$win"
    ;;

  logs)
    app="${1:?missing app (excel|word|powerpoint|outlook)}"
    lines="${2:-40}"
    case "$(printf '%s' "$app" | tr '[:upper:]' '[:lower:]')" in
      excel) bundle="com.microsoft.Excel" ;;
      word) bundle="com.microsoft.Word" ;;
      powerpoint|ppt) bundle="com.microsoft.Powerpoint" ;;
      outlook) bundle="com.microsoft.Outlook" ;;
      *) echo "unknown app for logs: $app" >&2; exit 1 ;;
    esac
    logdir="$HOME/Library/Containers/$bundle/Data/Library/Logs/Diagnostics"
    if [[ ! -d "$logdir" ]]; then
      echo "no diagnostics directory: $logdir" >&2
      exit 0
    fi
    latest="$(ls -t "$logdir"/*.log "$logdir"/*.txt 2>/dev/null | head -n 1 || true)"
    if [[ -z "$latest" ]]; then
      echo "no diagnostic logs in $logdir"
      exit 0
    fi
    echo "=== $latest ==="
    grep -iE 'ErrorCode|HResult|GeneralException|InvalidArgument|RichApi|Extensibility|Addin|WebView' "$latest" | tail -n "$lines" || echo "(no matching add-in errors)"
    ;;

  new-chat)
    ensure_ax
    app="${1:?missing app}"
    win="${2:-}"
    "$AX_BIN" press "$app" "New chat" "$win" >/dev/null 2>&1 || "$AX_BIN" press "$app" "+" "$win"
    ;;

  screenshot)
    ensure_ax
    app="${1:?missing app}"
    out="${2:?missing output.png}"
    win="${3:-}"
    frame="$("$AX_BIN" win-frame "$app" "$win")"
    screencapture -x -R "$frame" "$out"
    echo "captured $out ($frame)"
    ;;

  new-doc|close-doc|ribbon)
    osascript "$AS_SCRIPT" "$cmd" "$@"
    ;;

  expand-ribbon)
    osascript "$AS_SCRIPT" expand "$@"
    ;;

  open)
    ensure_ax
    app="${1:?missing app}"
    win="${2:-}"
    # If already open, return cleanly
    if "$AX_BIN" read "$app" "$win" >/dev/null 2>&1; then
      echo "already-open"
      exit 0
    fi
    # Try fast AX poke on the ribbon first, then AppleScript Home tab, then Home -> Add-ins popover
    if "$AX_BIN" poke "$app" "llm-office" "$win" >/dev/null 2>&1; then
      echo "opened-via-ax"
    elif osascript "$AS_SCRIPT" open "$app" "$win" >/dev/null 2>&1; then
      echo "opened-via-ribbon"
    else
      # Sideloaded add-in may not be pinned to Home yet after an Office restart: open via Home -> Add-ins popover
      osascript "$AS_SCRIPT" open-addins "$app" "$win" >/dev/null
      coords=""
      for _ in $(seq 1 12); do
        if coords="$("$AX_BIN" locate "$app" "llm-office" "$win" 2>/dev/null)" && [[ -n "$coords" ]]; then
          break
        fi
        sleep 0.4
      done
      if [[ -z "$coords" ]]; then
        echo "error: llm-office not found in Add-ins popover for $app" >&2
        exit 1
      fi
      # shellcheck disable=SC2086
      osascript -l JavaScript "$CLICK_JXA" $coords >/dev/null
      echo "opened-via-addins"
    fi
    # Wait up to 15s for AXWebArea to appear and render text
    for _ in $(seq 1 30); do
      if out="$("$AX_BIN" read "$app" "$win" 2>/dev/null)" && [[ -n "$out" ]]; then
        echo "ready"
        exit 0
      fi
      sleep 0.5
    done
    echo "error: task pane did not render within 15s" >&2
    exit 1
    ;;

  close)
    app="${1:?missing app}"
    win="${2:-}"
    osascript "$AS_SCRIPT" close "$app" "$win"
    ;;

  reload)
    app="${1:?missing app}"
    win="${2:-}"
    osascript "$AS_SCRIPT" close "$app" "$win" >/dev/null 2>&1 || true
    sleep 0.6
    "$0" open "$app" "$win"
    ;;

  wait)
    ensure_ax
    app="${1:?missing app}"
    win="${2:-}"
    timeout="${3:-90}"
    deadline=$(( $(date +%s) + timeout ))
    # Give streaming a brief moment to start if just pressed
    sleep 0.5
    while [[ $(date +%s) -lt $deadline ]]; do
      text="$("$AX_BIN" read "$app" "$win" 2>/dev/null || true)"
      if [[ -n "$text" ]] && ! is_streaming "$text"; then
        printf '%s\n' "$text"
        exit 0
      fi
      sleep 0.6
    done
    echo "error: timed out waiting for llm-office response after ${timeout}s" >&2
    "$AX_BIN" read "$app" "$win" >&2 || true
    exit 1
    ;;

  ask)
    ensure_ax
    app="${1:?missing app}"
    prompt="${2:?missing prompt}"
    win="${3:-}"
    timeout="${4:-90}"
    "$AX_BIN" ask "$app" "$prompt" "$win" >/dev/null
    # Wait briefly for streaming ([Stop]) to begin so wait doesn't return the stale idle screen.
    for _ in 1 2 3 4; do
      sleep 0.4
      t="$("$AX_BIN" read "$app" "$win" 2>/dev/null || true)"
      if is_streaming "$t"; then break; fi
    done
    "$0" wait "$app" "$win" "$timeout"
    ;;

  mode)
    ensure_ax
    app="${1:?missing app}"
    mode="${2:?missing mode (Read|Review|Append|Auto)}"
    win="${3:-}"
    "$AX_BIN" press "$app" "$mode" "$win"
    ;;

  confirm)
    ensure_ax
    app="${1:?missing app}"
    win="${2:-}"
    "$AX_BIN" type "$app" "DELETE" "$win" "DELETE"
    sleep 0.2
    "$AX_BIN" press "$app" "Apply" "$win"
    ;;

  click)
    x="${1:?missing x}"
    y="${2:?missing y}"
    osascript -l JavaScript "$CLICK_JXA" "$x" "$y"
    ;;

  help|-h|--help)
    sed -n '2,25p' "$0"
    ;;

  *)
    echo "unknown command: $cmd" >&2
    exit 1
    ;;
esac
