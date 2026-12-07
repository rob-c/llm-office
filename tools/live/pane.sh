#!/usr/bin/env bash
# Live macOS Accessibility wrapper for the llm-office task pane in Excel, Word,
# PowerPoint, and Outlook.
#
# Compiles ax.swift on demand into $TMPDIR/llm-office-live/ax so zero binaries
# are written inside the git repository.
#
# Usage:
#   pane.sh [--no-focus] <command> [args...]
#   pane.sh trusted
#   pane.sh is-vm
#   pane.sh windows       <app>
#   pane.sh window-id     <app> [doc]
#   pane.sh new-doc       <app>
#   pane.sh close-doc     <app> [title]
#   pane.sh open          <app> [doc]
#   pane.sh close         <app> [doc]
#   pane.sh reload        <app> [doc]
#   pane.sh read          <app> [doc]
#   pane.sh tree          <app> [doc]
#   pane.sh dump-ax       <app> [doc]
#   pane.sh dump-json     <app> [doc]
#   pane.sh press         <app> <label> [doc]
#   pane.sh click-control <app> <label> [doc] [mods]
#   pane.sh click-element <app> <title-or-substr> [doc]
#   pane.sh expand        <app> [match] [doc]
#   pane.sh expand-all    <app> [doc]
#   pane.sh type          <app> <text> [doc] [field-hint]
#   pane.sh key           <app> <keyname> [mods] [doc]
#   pane.sh scroll        <app> <up|down|top|bottom> [doc]
#   pane.sh ask           <app> <prompt> [doc] [timeout-sec]
#   pane.sh wait          <app> [doc] [timeout-sec]
#   pane.sh wait-turn     <app> [doc] [timeout-sec]
#   pane.sh wait-cards    <app> [doc] [timeout-sec]
#   pane.sh wait-text     <app> <regex> [doc] [timeout-sec]
#   pane.sh screenshot    <app> <out.png> [doc]
#   pane.sh mode          <app> <Read|Review|Append|Auto> [doc]
#   pane.sh confirm       <app> [doc]       # types DELETE and clicks Apply
#   pane.sh trace         <app> [doc]       # expands Thought & Office actions, then reads pane
#   pane.sh inspect       <app> [doc]       # independent AppleScript ground-truth document JSON
#   pane.sh logs          <app> [lines]     # scan Office Diagnostics log for add-in ErrorCode/HResult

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
  if printf '%s\n' "$text" | grep -qE '^\[Stop\]$|^\[Send\] \(disabled\)$|^Thinking…|^Model is thinking…|^Step [0-9]+|^Applying…|^Retrying \('; then
    return 0
  fi
  # Guard against partial AX reads mid-repaint: an idle pane always exposes [Send].
  if ! printf '%s\n' "$text" | grep -qE '^\[Send\]$'; then
    return 0
  fi
  return 1
}

has_stop_button() {
  local text="$1"
  printf '%s\n' "$text" | grep -qE '^\[Stop\]$'
}

is_turn_settled() {
  local text="$1"
  # Plan gate pauses turn waiting for human input.
  if printf '%s\n' "$text" | grep -qE '^\[Run it\]$'; then
    return 0
  fi
  # Stop must be gone, Send must be enabled, and no active live-phase label visible.
  if has_stop_button "$text"; then
    return 1
  fi
  if printf '%s\n' "$text" | grep -qE '^\[Send\] \(disabled\)$|^Thinking…|^Model is thinking…|^Step [0-9]+|^Applying…|^Retrying \('; then
    return 1
  fi
  if ! printf '%s\n' "$text" | grep -qE '^\[Send\]$'; then
    return 1
  fi
  return 0
}

is_settings_open() {
  local text="$1"
  if printf '%s\n' "$text" | grep -qE '^\[Back to chat\]$' && printf '%s\n' "$text" | grep -qiE 'API key|Base URL|Save settings|Clear all'; then
    return 0
  fi
  return 1
}

# Support optional leading --no-focus flag before subcommand.
while [[ $# -gt 0 ]]; do
  case "$1" in
    --no-focus)
      export LLMO_NO_FOCUS=1
      shift
      ;;
    *)
      break
      ;;
  esac
done

cmd="${1:-help}"
shift || true

case "$cmd" in
  trusted|is-vm)
    ensure_ax
    "$AX_BIN" "$cmd"
    ;;

  windows|window-id|read|tree|dump-ax|dump-json|press|click-control|click-element|expand|expand-all|type|key|scroll|win-frame|locate|poke)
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
    # Safety guard: never screenshot while Settings panel is open (protects credentials).
    pane_text="$("$AX_BIN" --no-retry read "$app" "$win" 2>/dev/null || true)"
    if [[ -n "$pane_text" ]] && is_settings_open "$pane_text"; then
      echo "error: refusing to take screenshot while Settings panel is open" >&2
      exit 1
    fi
    wid="$("$AX_BIN" window-id "$app" "$win")"
    screencapture -x -o -l "$wid" "$out"
    echo "captured $out (window-id=$wid)"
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
    if "$AX_BIN" --no-retry read "$app" "$win" >/dev/null 2>&1; then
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
        if coords="$("$AX_BIN" --no-retry locate "$app" "llm-office" "$win" 2>/dev/null)" && [[ -n "$coords" ]]; then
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
      if out="$("$AX_BIN" --no-retry read "$app" "$win" 2>/dev/null)" && [[ -n "$out" ]]; then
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

  wait-turn)
    ensure_ax
    app="${1:?missing app}"
    win="${2:-}"
    timeout="${3:-240}"
    stuck_limit="${LLMO_STUCK_SEC:-180}"
    heartbeat_interval="${LLMO_HEARTBEAT_SEC:-15}"
    start_ts="$(date +%s)"
    deadline=$(( start_ts + timeout ))
    last_heartbeat="$start_ts"
    last_change_ts="$start_ts"
    prev_text=""

    # Brief pause so streaming can engage right after pressing Send.
    sleep 0.5

    while true; do
      now="$(date +%s)"
      elapsed=$(( now - start_ts ))
      if [[ $now -ge $deadline ]]; then
        echo "TIMEOUT: timed out waiting for llm-office turn after ${timeout}s" >&2
        "$AX_BIN" --no-retry read "$app" "$win" >&2 || true
        exit 124
      fi

      rc=0
      text="$("$AX_BIN" read "$app" "$win")" || rc=$?
      if [[ $rc -eq 75 ]]; then
        echo "HARNESS_ERROR: ax read failed during wait-turn" >&2
        exit 75
      elif [[ $rc -ne 0 ]]; then
        text=""
      fi

      if [[ "$text" != "$prev_text" ]]; then
        prev_text="$text"
        last_change_ts="$now"
      fi

      unchanged=$(( now - last_change_ts ))

      # Heartbeat every 15s so callers never mistake a long turn for a silent hang.
      if [[ $(( now - last_heartbeat )) -ge $heartbeat_interval ]]; then
        status="waiting"
        if has_stop_button "$text"; then
          status="streaming"
        elif is_turn_settled "$text"; then
          status="settling"
        fi
        echo "[wait-turn] elapsed=${elapsed}s status=${status} unchanged=${unchanged}s" >&2
        last_heartbeat="$now"
      fi

      # Stuck detection: pane tree unchanged >= 180s while Stop is still visible.
      if [[ -n "$text" ]] && has_stop_button "$text" && [[ $unchanged -ge $stuck_limit ]]; then
        echo "STUCK: pane unchanged for ${unchanged}s while Stop is visible (limit=${stuck_limit}s)" >&2
        if [[ -n "${LLMO_STUCK_SCREENSHOT:-}" ]]; then
          "$0" screenshot "$app" "$LLMO_STUCK_SCREENSHOT" "$win" >&2 || true
        fi
        "$AX_BIN" press "$app" "Stop" "$win" >/dev/null 2>&1 || true
        exit 76
      fi

      # Settled check: Stop gone, Send enabled, and tree identical across two reads 1s apart.
      if [[ -n "$text" ]] && is_turn_settled "$text"; then
        sleep 1
        rc2=0
        text2="$("$AX_BIN" read "$app" "$win")" || rc2=$?
        if [[ $rc2 -eq 75 ]]; then
          echo "HARNESS_ERROR: ax read failed during wait-turn stability confirmation" >&2
          exit 75
        fi
        if [[ $rc2 -eq 0 && "$text2" == "$text" ]] && is_turn_settled "$text2"; then
          printf '%s\n' "$text2"
          exit 0
        fi
        if [[ "$text2" != "$prev_text" ]]; then
          prev_text="$text2"
          last_change_ts="$(date +%s)"
        fi
      fi

      sleep 0.6
    done
    ;;

  wait-cards)
    ensure_ax
    app="${1:?missing app}"
    win="${2:-}"
    timeout="${3:-5}"
    start_ts="$(date +%s)"
    deadline=$(( start_ts + timeout ))
    while [[ $(date +%s) -le $deadline ]]; do
      text="$("$AX_BIN" read "$app" "$win" 2>/dev/null || true)"
      if printf '%s\n' "$text" | grep -qE '^\[(Apply|Apply all \([0-9]+\)|Confirm & apply all|Discard)\]'; then
        printf '%s\n' "$text"
        exit 0
      fi
      sleep 0.5
    done
    exit 1
    ;;

  wait-text)
    ensure_ax
    app="${1:?missing app}"
    pattern="${2:?missing regex pattern}"
    win="${3:-}"
    timeout="${4:-30}"
    start_ts="$(date +%s)"
    deadline=$(( start_ts + timeout ))
    last_heartbeat="$start_ts"
    while [[ $(date +%s) -le $deadline ]]; do
      now="$(date +%s)"
      if [[ $(( now - last_heartbeat )) -ge 15 ]]; then
        echo "[wait-text] elapsed=$(( now - start_ts ))s waiting for /$pattern/" >&2
        last_heartbeat="$now"
      fi
      text="$("$AX_BIN" read "$app" "$win" 2>/dev/null || true)"
      if printf '%s\n' "$text" | grep -qE "$pattern"; then
        printf '%s\n' "$text"
        exit 0
      fi
      sleep 0.5
    done
    echo "TIMEOUT: pattern '$pattern' did not appear within ${timeout}s" >&2
    exit 124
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
    if [[ "${LLMO_NO_FOCUS:-0}" == "1" ]]; then
      echo "error: refused in --no-focus mode: 'click' posts synthetic pointer events" >&2
      exit 77
    fi
    x="${1:?missing x}"
    y="${2:?missing y}"
    osascript -l JavaScript "$CLICK_JXA" "$x" "$y"
    ;;

  help|-h|--help)
    sed -n '2,42p' "$0"
    ;;

  *)
    echo "unknown command: $cmd" >&2
    exit 1
    ;;
esac
