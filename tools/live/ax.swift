// Direct macOS Accessibility driver for the llm-office task pane inside Office apps.
//
// Walks the AXUIElement tree of Microsoft Excel, Word, PowerPoint, or Outlook directly
// via ApplicationServices (much faster and more reliable than System Events AppleScript
// when inspecting WKWebView content inside AXWebArea).
//
// Global flags (before subcommand, or via LLMO_NO_FOCUS=1 env var):
//   --no-focus       Refuse focus-stealing / CGEvent / activate() operations
//   --allow-focus    Permit focus operations inside a VM (kern.hv_vmm_present == 1)
//   --no-retry       Disable transient AX retry backoff (for quick probes)
//
// Usage:
//   ax trusted
//   ax is-vm
//   ax windows       <app>
//   ax window-id     <app> [doc-prefix]
//   ax read          <app> [doc-prefix]
//   ax tree          <app> [doc-prefix]
//   ax dump-ax       <app> [doc-prefix]
//   ax dump-json     <app> [doc-prefix]
//   ax press         <app> <label> [doc-prefix]
//   ax click-control <app> <label> [doc-prefix] [mods]
//   ax click-element <app> <title-or-substr> [doc-prefix]
//   ax expand        <app> [match] [doc-prefix]
//   ax expand-all    <app> [doc-prefix]
//   ax type          <app> <text> [doc-prefix] [field-hint]
//   ax key           <app> <keyname> [mods] [doc-prefix]
//   ax scroll        <app> <up|down|top|bottom> [doc-prefix]
//   ax win-frame     <app> [doc-prefix]
//   ax ask           <app> <prompt> [doc-prefix]
//   ax locate        <app> <label> [doc-prefix]
//   ax poke          <app> <label> [doc-prefix]

import AppKit
import ApplicationServices
import Darwin
import Foundation

// ───────────────────────────────────────────────────────────────── config & errors

let AXLinkRole = "AXLink"
let HARNESS_ERROR_EXIT: Int32 = 75
let NO_FOCUS_EXIT: Int32 = 77
let RETRY_BACKOFF_US: [useconds_t] = [500_000, 1_000_000, 2_000_000]

var gRetryEnabled = true
var gNoFocus = false

func isRunningInVM() -> Bool {
  var value: Int32 = 0
  var size = MemoryLayout<Int32>.size
  let rc = sysctlbyname("kern.hv_vmm_present", &value, &size, nil, 0)
  return rc == 0 && value != 0
}

func die(_ msg: String, code: Int32 = 1) -> Never {
  FileHandle.standardError.write(Data((msg + "\n").utf8))
  exit(code)
}

func dieHarness(_ msg: String) -> Never {
  FileHandle.standardError.write(Data(("HARNESS_ERROR: " + msg + "\n").utf8))
  exit(HARNESS_ERROR_EXIT)
}

func requireFocusAllowed(_ command: String) {
  if gNoFocus {
    die(
      "refused in --no-focus mode: '\(command)' would steal focus, activate an app, or post synthetic input (CGEvent)",
      code: NO_FOCUS_EXIT
    )
  }
}

// ───────────────────────────────────────────────────────────────── AX helpers with retry

/// Read an AX attribute, retrying transient kAXErrorCannotComplete with 0.5s / 1.0s / 2.0s backoff.
func copyAttrWithRetry(_ el: AXUIElement, _ name: String) -> (AXError, AnyObject?) {
  var value: AnyObject?
  var err = AXUIElementCopyAttributeValue(el, name as CFString, &value)
  if err != .cannotComplete || !gRetryEnabled {
    return (err, err == .success ? value : nil)
  }
  for delay in RETRY_BACKOFF_US {
    usleep(delay)
    value = nil
    err = AXUIElementCopyAttributeValue(el, name as CFString, &value)
    if err != .cannotComplete {
      return (err, err == .success ? value : nil)
    }
  }
  dieHarness("AX attribute '\(name)' returned kAXErrorCannotComplete after \(RETRY_BACKOFF_US.count) retries")
}

func attr(_ el: AXUIElement, _ name: String) -> AnyObject? {
  let (_, value) = copyAttrWithRetry(el, name)
  return value
}

func str(_ el: AXUIElement, _ name: String) -> String {
  (attr(el, name) as? String) ?? ""
}

func boolAttr(_ el: AXUIElement, _ name: String) -> Bool? {
  if let b = attr(el, name) as? Bool { return b }
  if let n = attr(el, name) as? NSNumber { return n.boolValue }
  return nil
}

func kids(_ el: AXUIElement) -> [AXUIElement] {
  (attr(el, kAXChildrenAttribute) as? [AXUIElement]) ?? []
}

func actions(_ el: AXUIElement) -> [String] {
  var names: CFArray?
  var err = AXUIElementCopyActionNames(el, &names)
  if err == .cannotComplete && gRetryEnabled {
    for delay in RETRY_BACKOFF_US {
      usleep(delay)
      names = nil
      err = AXUIElementCopyActionNames(el, &names)
      if err != .cannotComplete { break }
    }
    if err == .cannotComplete {
      dieHarness("AXUIElementCopyActionNames returned kAXErrorCannotComplete after \(RETRY_BACKOFF_US.count) retries")
    }
  }
  guard err == .success, let list = names as? [String] else { return [] }
  return list
}

func labelOf(_ el: AXUIElement) -> String {
  for key in [kAXTitleAttribute, kAXDescriptionAttribute, kAXHelpAttribute] {
    let s = str(el, key).trimmingCharacters(in: .whitespacesAndNewlines)
    if !s.isEmpty { return s }
  }
  return ""
}

func allLabels(_ el: AXUIElement) -> [String] {
  var out: [String] = []
  for key in [kAXTitleAttribute, kAXDescriptionAttribute, kAXHelpAttribute, kAXPlaceholderValueAttribute] {
    let s = str(el, key).trimmingCharacters(in: .whitespacesAndNewlines)
    if !s.isEmpty { out.append(s) }
  }
  return out
}

func frameOf(_ el: AXUIElement) -> CGRect? {
  guard let pVal = attr(el, kAXPositionAttribute),
        let sVal = attr(el, kAXSizeAttribute) else { return nil }
  var pos = CGPoint.zero
  var size = CGSize.zero
  AXValueGetValue(pVal as! AXValue, .cgPoint, &pos)
  AXValueGetValue(sVal as! AXValue, .cgSize, &size)
  return CGRect(origin: pos, size: size)
}

func isDisclosureOpen(_ el: AXUIElement) -> Bool {
  if boolAttr(el, kAXExpandedAttribute) == true { return true }
  if let n = attr(el, kAXValueAttribute) as? NSNumber, n.intValue == 1 { return true }
  let lbl = labelOf(el)
  if lbl.hasPrefix("▾") { return true }
  return false
}

func resolveAppName(_ raw: String) -> String {
  switch raw.lowercased() {
  case "excel", "xlsx": return "Microsoft Excel"
  case "word", "docx": return "Microsoft Word"
  case "powerpoint", "ppt", "pptx": return "Microsoft PowerPoint"
  case "outlook", "mail": return "Microsoft Outlook"
  default: return raw
  }
}

func runningApp(_ rawName: String) -> NSRunningApplication? {
  let name = resolveAppName(rawName)
  return NSWorkspace.shared.runningApplications.first { $0.localizedName == name }
}

func appElement(_ rawName: String) -> AXUIElement {
  guard let app = runningApp(rawName) else {
    dieHarness("not running: \(resolveAppName(rawName))")
  }
  return AXUIElementCreateApplication(app.processIdentifier)
}

func normalizedDocumentName(_ el: AXUIElement) -> String {
  let raw = str(el, kAXDocumentAttribute)
  if raw.isEmpty { return "" }
  if let url = URL(string: raw), url.isFileURL {
    return url.lastPathComponent
  }
  return raw.removingPercentEncoding ?? raw
}

func matchWindow(_ wins: [AXUIElement], named: String?) -> AXUIElement? {
  if let name = named, !name.isEmpty {
    // 1. Exact title match
    if let exact = wins.first(where: { str($0, kAXTitleAttribute) == name }) { return exact }
    // 2. Exact document filename or URL match
    if let docExact = wins.first(where: {
      let doc = normalizedDocumentName($0)
      let rawDoc = str($0, kAXDocumentAttribute)
      return !doc.isEmpty && (doc == name || rawDoc == name)
    }) { return docExact }
    // 3. Case-insensitive prefix on title or document
    let lower = name.lowercased()
    if let prefix = wins.first(where: {
      str($0, kAXTitleAttribute).lowercased().hasPrefix(lower)
        || normalizedDocumentName($0).lowercased().hasPrefix(lower)
    }) { return prefix }
    // 4. Case-insensitive substring on title or document
    if let partial = wins.first(where: {
      str($0, kAXTitleAttribute).localizedCaseInsensitiveContains(name)
        || normalizedDocumentName($0).localizedCaseInsensitiveContains(name)
        || str($0, kAXDocumentAttribute).localizedCaseInsensitiveContains(name)
    }) { return partial }
    return nil
  }
  if let w = wins.first(where: { findWebAreas($0).first != nil }) { return w }
  return wins.first
}

/// Resolve the target Office window with automatic retry (0.5s, 1.0s, 2.0s) on missing window or transient AX error.
func targetWindow(_ rawApp: String, named: String?) -> AXUIElement {
  let delays: [useconds_t] = gRetryEnabled ? RETRY_BACKOFF_US : []
  var lastNames = ""
  for attempt in 0...delays.count {
    if let app = runningApp(rawApp) {
      let axApp = AXUIElementCreateApplication(app.processIdentifier)
      let wins = (attr(axApp, kAXWindowsAttribute) as? [AXUIElement]) ?? []
      if let found = matchWindow(wins, named: named) {
        return found
      }
      lastNames = wins.map { str($0, kAXTitleAttribute) }.joined(separator: ", ")
    }
    if attempt < delays.count {
      usleep(delays[attempt])
    }
  }
  if let name = named, !name.isEmpty {
    dieHarness("no window matching '\(name)' in \(resolveAppName(rawApp)) after \(delays.count) retries (open: \(lastNames))")
  }
  dieHarness("no open windows in \(resolveAppName(rawApp)) after \(delays.count) retries")
}

/// Resolve both window and llm-office task pane with retry backoff on missing pane.
func targetPane(_ rawApp: String, named: String?) -> (AXUIElement, AXUIElement) {
  let delays: [useconds_t] = gRetryEnabled ? RETRY_BACKOFF_US : []
  for attempt in 0...delays.count {
    let win = targetWindow(rawApp, named: named)
    if let pane = findPane(win) {
      return (win, pane)
    }
    if attempt < delays.count {
      usleep(delays[attempt])
    }
  }
  dieHarness("no task pane (AXWebArea) open in \(resolveAppName(rawApp)) after \(delays.count) retries")
}

/// Look up the CGWindowID matching the target Office window via CGWindowListCopyWindowInfo.
func resolveWindowID(_ rawApp: String, named: String?) -> CGWindowID {
  let delays: [useconds_t] = gRetryEnabled ? RETRY_BACKOFF_US : []
  for attempt in 0...delays.count {
    if let app = runningApp(rawApp) {
      let pid = app.processIdentifier
      let axWin = targetWindow(rawApp, named: named)
      let axTitle = str(axWin, kAXTitleAttribute)
      let axFrame = frameOf(axWin)

      let listOptions: [CGWindowListOption] = [
        [.optionOnScreenOnly, .excludeDesktopElements],
        [.optionAll, .excludeDesktopElements],
      ]
      for opt in listOptions {
        guard let rawList = CGWindowListCopyWindowInfo(opt, kCGNullWindowID) as? [[String: Any]] else {
          continue
        }
        let pidWindows = rawList.filter { info in
          guard let ownerPid = (info[kCGWindowOwnerPID as String] as? NSNumber)?.int32Value, ownerPid == pid else {
            return false
          }
          let layer = (info[kCGWindowLayer as String] as? NSNumber)?.intValue ?? -1
          return layer == 0
        }
        if pidWindows.isEmpty { continue }

        // 1. Exact title match (tie-break by AX frame proximity if available)
        if !axTitle.isEmpty {
          let exactMatches = pidWindows.filter { ($0[kCGWindowName as String] as? String) == axTitle }
          if let best = pickClosestWindow(exactMatches, to: axFrame),
             let wid = (best[kCGWindowNumber as String] as? NSNumber)?.uint32Value {
            return CGWindowID(wid)
          }
        }

        // 2. Match by AX frame bounds (works even if CGWindowName is empty without Screen Recording permission)
        if let f = axFrame, f.width > 0 && f.height > 0 {
          if let best = pickClosestWindow(pidWindows, to: f, maxDelta: 16),
             let wid = (best[kCGWindowNumber as String] as? NSNumber)?.uint32Value {
            return CGWindowID(wid)
          }
        }

        // 3. Substring match on named doc-prefix
        if let prefix = named, !prefix.isEmpty {
          let subMatches = pidWindows.filter {
            (($0[kCGWindowName as String] as? String) ?? "").localizedCaseInsensitiveContains(prefix)
          }
          if let best = pickClosestWindow(subMatches, to: axFrame),
             let wid = (best[kCGWindowNumber as String] as? NSNumber)?.uint32Value {
            return CGWindowID(wid)
          }
        }

        // 4. Fallback: largest normal window owned by PID
        if let largest = pidWindows.max(by: { windowArea($0) < windowArea($1) }),
           let wid = (largest[kCGWindowNumber as String] as? NSNumber)?.uint32Value {
          return CGWindowID(wid)
        }
      }
    }
    if attempt < delays.count {
      usleep(delays[attempt])
    }
  }
  dieHarness("could not resolve CGWindowID for \(resolveAppName(rawApp))")
}

func cgBounds(_ info: [String: Any]) -> CGRect? {
  guard let dict = info[kCGWindowBounds as String] as? NSDictionary else { return nil }
  var rect = CGRect.zero
  return CGRectMakeWithDictionaryRepresentation(dict, &rect) ? rect : nil
}

func windowArea(_ info: [String: Any]) -> CGFloat {
  guard let r = cgBounds(info) else { return 0 }
  return r.width * r.height
}

func pickClosestWindow(_ list: [[String: Any]], to target: CGRect?, maxDelta: CGFloat? = nil) -> [String: Any]? {
  if list.isEmpty { return nil }
  guard let target = target else { return list.first }
  var best: [String: Any]? = nil
  var bestDist = CGFloat.greatestFiniteMagnitude
  for info in list {
    guard let r = cgBounds(info) else { continue }
    let dist = abs(r.origin.x - target.origin.x)
      + abs(r.origin.y - target.origin.y)
      + abs(r.size.width - target.size.width)
      + abs(r.size.height - target.size.height)
    if dist < bestDist {
      bestDist = dist
      best = info
    }
  }
  if let limit = maxDelta, bestDist > limit { return nil }
  return best ?? list.first
}

// ───────────────────────────────────────────────────────────────── tree search

/// Find all AXWebAreas inside a root element (depth-limited to avoid runaway Office chrome).
func findWebAreas(_ root: AXUIElement, maxDepth: Int = 22) -> [AXUIElement] {
  var result: [AXUIElement] = []
  func walk(_ el: AXUIElement, _ depth: Int) {
    if depth > maxDepth { return }
    if str(el, kAXRoleAttribute) == "AXWebArea" {
      result.append(el)
      return
    }
    for c in kids(el) { walk(c, depth + 1) }
  }
  walk(root, 0)
  return result
}

/// Choose the llm-office task pane AXWebArea if more than one web area exists (e.g. Outlook reading pane + add-in).
func findPane(_ win: AXUIElement) -> AXUIElement? {
  let areas = findWebAreas(win)
  if areas.isEmpty { return nil }
  if areas.count == 1 { return areas[0] }
  for area in areas {
    let title = str(area, kAXTitleAttribute)
    let url = str(area, "AXURL")
    if title.localizedCaseInsensitiveContains("llm-office") || url.localizedCaseInsensitiveContains("llm-office") {
      return area
    }
    let text = collectText(area, maxNodes: 80).joined(separator: " ")
    if text.localizedCaseInsensitiveContains("llm-office") || text.contains("[Send]") || text.contains("Network Guard") {
      return area
    }
  }
  return areas.last
}

/// Dump the pane AX tree as structured JSON nodes capped at depth 40.
func dumpPaneJSON(_ root: AXUIElement, maxDepth: Int = 40, maxNodes: Int = 25000) -> String {
  var visited = 0
  func serialize(_ el: AXUIElement, _ depth: Int) -> [String: Any] {
    visited += 1
    let role = str(el, kAXRoleAttribute)
    let subrole = str(el, kAXSubroleAttribute)
    let title = str(el, kAXTitleAttribute)
    let rawDesc = str(el, kAXDescriptionAttribute)
    let desc = rawDesc.isEmpty ? str(el, kAXHelpAttribute) : rawDesc
    let enabled = boolAttr(el, kAXEnabledAttribute) ?? true

    let valueObj: Any
    let rawVal = attr(el, kAXValueAttribute)
    if let s = rawVal as? String {
      valueObj = (subrole == kAXSecureTextFieldSubrole && !s.isEmpty) ? "••••" : s
    } else if let n = rawVal as? NSNumber {
      valueObj = n.intValue
    } else if role == kAXDisclosureTriangleRole, let exp = boolAttr(el, kAXExpandedAttribute) {
      valueObj = exp ? 1 : 0
    } else if role == kAXButtonRole,
              let classes = attr(el, "AXDOMClassList") as? [String],
              classes.contains("active") {
      valueObj = 1
    } else {
      valueObj = ""
    }

    // Ensure disclosure triangles consistently report 1 (expanded) or 0 (collapsed).
    let finalValue: Any
    if role == kAXDisclosureTriangleRole {
      finalValue = isDisclosureOpen(el) ? 1 : 0
    } else {
      finalValue = valueObj
    }

    let frameObj: Any
    if let f = frameOf(el) {
      frameObj = [
        "x": Int(f.origin.x),
        "y": Int(f.origin.y),
        "w": Int(f.size.width),
        "h": Int(f.size.height),
      ]
    } else {
      frameObj = NSNull()
    }

    var childNodes: [[String: Any]] = []
    if depth < maxDepth && visited < maxNodes {
      for c in kids(el) {
        if visited >= maxNodes { break }
        childNodes.append(serialize(c, depth + 1))
      }
    }

    return [
      "role": role,
      "title": title,
      "description": desc,
      "value": finalValue,
      "enabled": enabled,
      "frame": frameObj,
      "children": childNodes,
    ]
  }

  let tree = serialize(root, 0)
  guard let data = try? JSONSerialization.data(withJSONObject: tree, options: [.sortedKeys]),
        let json = String(data: data, encoding: .utf8) else {
    die("failed to encode dump-json output")
  }
  return json
}

/// Collect readable lines from a WebArea in visual order.
func collectText(_ root: AXUIElement, maxNodes: Int = 4000) -> [String] {
  var out: [String] = []
  var visited = 0
  func walk(_ el: AXUIElement, _ depth: Int) {
    if depth > 40 || visited > maxNodes { return }
    visited += 1
    let role = str(el, kAXRoleAttribute)
    if role == kAXStaticTextRole {
      let t = str(el, kAXValueAttribute).trimmingCharacters(in: .whitespacesAndNewlines)
      if !t.isEmpty { out.append(t) }
      return
    }
    if role == kAXButtonRole || role == kAXRadioButtonRole || role == kAXCheckBoxRole || role == kAXDisclosureTriangleRole || role == AXLinkRole {
      let title = labelOf(el)
      var childText = ""
      if title.isEmpty {
        var parts: [String] = []
        for c in kids(el) {
          let ct = str(c, kAXValueAttribute).trimmingCharacters(in: .whitespacesAndNewlines)
          if !ct.isEmpty { parts.append(ct) }
        }
        childText = parts.joined(separator: " ")
      }
      let shown = title.isEmpty ? childText : title
      let enabled = boolAttr(el, kAXEnabledAttribute) ?? true
      let val = attr(el, kAXValueAttribute)
      let stateTag: String
      if role == kAXCheckBoxRole || role == kAXRadioButtonRole {
        let on = (val as? NSNumber)?.intValue == 1
        stateTag = on ? " [on]" : " [off]"
      } else if !enabled {
        stateTag = " (disabled)"
      } else {
        stateTag = ""
      }
      if !shown.isEmpty {
        let prefix: String
        let suffix: String
        if role == AXLinkRole {
          prefix = "<"; suffix = ">"
        } else if role == kAXDisclosureTriangleRole {
          let open = isDisclosureOpen(el)
          let hasArrow = shown.hasPrefix("▸") || shown.hasPrefix("▾")
          prefix = hasArrow ? "[" : (open ? "[▾ " : "[▸ ")
          suffix = "]"
        } else {
          prefix = "["; suffix = "]"
        }
        out.append("\(prefix)\(shown)\(suffix)\(stateTag)")
      }
      return
    }
    if role == kAXTextAreaRole || role == kAXTextFieldRole || role == kAXPopUpButtonRole {
      let ph = str(el, kAXPlaceholderValueAttribute)
      let lbl = labelOf(el)
      let v = str(el, kAXValueAttribute)
      let name = !lbl.isEmpty ? lbl : (!ph.isEmpty ? ph : role)
      let safe = (str(el, kAXSubroleAttribute) == kAXSecureTextFieldSubrole && !v.isEmpty) ? "••••" : v
      out.append("{\(name): \(safe)}")
      return
    }
    for c in kids(el) { walk(c, depth + 1) }
  }
  walk(root, 0)
  return out
}

func collectControlsJSON(_ root: AXUIElement) -> String {
  var items: [[String: Any]] = []
  var visited = 0
  func walk(_ el: AXUIElement, _ depth: Int) {
    if depth > 40 || visited > 4000 { return }
    visited += 1
    let role = str(el, kAXRoleAttribute)
    let interesting = [
      kAXButtonRole, kAXRadioButtonRole, kAXCheckBoxRole, kAXDisclosureTriangleRole,
      AXLinkRole, kAXTextAreaRole, kAXTextFieldRole, kAXPopUpButtonRole,
    ]
    if interesting.contains(role) {
      let subrole = str(el, kAXSubroleAttribute)
      var title = labelOf(el)
      if title.isEmpty {
        title = kids(el).map { str($0, kAXValueAttribute) }.joined(separator: " ").trimmingCharacters(in: .whitespacesAndNewlines)
      }
      let rawVal = str(el, kAXValueAttribute)
      let val = (subrole == kAXSecureTextFieldSubrole && !rawVal.isEmpty) ? "••••" : rawVal
      var entry: [String: Any] = [
        "role": role,
        "title": title,
        "description": str(el, kAXDescriptionAttribute),
        "help": str(el, kAXHelpAttribute),
        "placeholder": str(el, kAXPlaceholderValueAttribute),
        "enabled": boolAttr(el, kAXEnabledAttribute) ?? true,
        "actions": actions(el),
      ]
      if !val.isEmpty { entry["value"] = val }
      if let num = attr(el, kAXValueAttribute) as? NSNumber, role == kAXCheckBoxRole || role == kAXRadioButtonRole {
        entry["checked"] = num.intValue == 1
      }
      if let f = frameOf(el) {
        entry["frame"] = ["x": Int(f.origin.x), "y": Int(f.origin.y), "w": Int(f.size.width), "h": Int(f.size.height)]
      }
      items.append(entry)
      return
    }
    for c in kids(el) { walk(c, depth + 1) }
  }
  walk(root, 0)
  let payload: [String: Any] = [
    "title": str(root, kAXTitleAttribute),
    "url": str(root, "AXURL"),
    "controls": items,
    "lines": collectText(root),
  ]
  guard let data = try? JSONSerialization.data(withJSONObject: payload, options: [.prettyPrinted, .sortedKeys]),
        let json = String(data: data, encoding: .utf8) else {
    die("failed to encode JSON")
  }
  return json
}

/// Find element matching label (exact match first, then case-insensitive substring).
func findElement(_ root: AXUIElement, matching target: String, roles: Set<String>?, maxDepth: Int = 40) -> AXUIElement? {
  var exact: AXUIElement? = nil
  var partial: AXUIElement? = nil
  let needle = target.trimmingCharacters(in: .whitespacesAndNewlines).lowercased()

  func walk(_ el: AXUIElement, _ depth: Int) {
    if depth > maxDepth || exact != nil { return }
    let role = str(el, kAXRoleAttribute)
    let roleOk = roles == nil || roles!.contains(role)
    if roleOk {
      var candidates = allLabels(el)
      if role == kAXStaticTextRole {
        let val = str(el, kAXValueAttribute).trimmingCharacters(in: .whitespacesAndNewlines)
        if !val.isEmpty { candidates.append(val) }
      }
      if role == kAXButtonRole || role == AXLinkRole || role == kAXRadioButtonRole || role == kAXCheckBoxRole || role == kAXDisclosureTriangleRole {
        let childText = kids(el).map { str($0, kAXValueAttribute) }.joined(separator: " ").trimmingCharacters(in: .whitespacesAndNewlines)
        if !childText.isEmpty { candidates.append(childText) }
      }
      for c in candidates {
        let lc = c.lowercased()
        if lc == needle { exact = el; return }
        if partial == nil && lc.contains(needle) { partial = el }
      }
    }
    for c in kids(el) { walk(c, depth + 1) }
  }
  walk(root, 0)
  return exact ?? partial
}

func findFirst(_ root: AXUIElement, where pred: (AXUIElement) -> Bool, maxDepth: Int = 40) -> AXUIElement? {
  func walk(_ el: AXUIElement, _ depth: Int) -> AXUIElement? {
    if depth > maxDepth { return nil }
    if pred(el) { return el }
    for c in kids(el) {
      if let hit = walk(c, depth + 1) { return hit }
    }
    return nil
  }
  return walk(root, 0)
}

func collectCollapsedDisclosures(_ root: AXUIElement, maxDepth: Int = 40) -> [(AXUIElement, String)] {
  var found: [(AXUIElement, String)] = []
  var allOrdinal = 0
  func walk(_ el: AXUIElement, _ depth: Int) {
    if depth > maxDepth { return }
    let role = str(el, kAXRoleAttribute)
    if role == kAXDisclosureTriangleRole {
      let ordinal = allOrdinal
      allOrdinal += 1
      if !isDisclosureOpen(el) {
        var lbl = labelOf(el)
        if lbl.isEmpty {
          lbl = kids(el).map { str($0, kAXValueAttribute) }.joined(separator: " ").trimmingCharacters(in: .whitespacesAndNewlines)
        }
        found.append((el, "\(lbl)#\(ordinal)"))
      }
    }
    for c in kids(el) { walk(c, depth + 1) }
  }
  walk(root, 0)
  return found
}

func performActionWithRetry(_ el: AXUIElement, _ action: String) -> AXError {
  var err = AXUIElementPerformAction(el, action as CFString)
  if err != .cannotComplete || !gRetryEnabled { return err }
  for delay in RETRY_BACKOFF_US {
    usleep(delay)
    err = AXUIElementPerformAction(el, action as CFString)
    if err != .cannotComplete { return err }
  }
  dieHarness("AXUIElementPerformAction('\(action)') returned kAXErrorCannotComplete after \(RETRY_BACKOFF_US.count) retries")
}

func pressElement(_ el: AXUIElement) -> Bool {
  let acts = actions(el)
  if acts.contains(kAXPressAction) {
    return performActionWithRetry(el, kAXPressAction) == .success
  }
  if acts.contains("AXConfirm") {
    return performActionWithRetry(el, "AXConfirm") == .success
  }
  return performActionWithRetry(el, kAXPressAction) == .success
}

func cgClick(_ pt: CGPoint, flags: CGEventFlags = []) {
  guard let down = CGEvent(mouseEventSource: nil, mouseType: .leftMouseDown, mouseCursorPosition: pt, mouseButton: .left),
        let up = CGEvent(mouseEventSource: nil, mouseType: .leftMouseUp, mouseCursorPosition: pt, mouseButton: .left) else {
    return
  }
  if !flags.isEmpty {
    down.flags = flags
    up.flags = flags
  }
  down.post(tap: .cghidEventTap)
  usleep(50_000)
  up.post(tap: .cghidEventTap)
}

func parseFlags(_ raw: String) -> CGEventFlags {
  var f: CGEventFlags = []
  for part in raw.lowercased().split(separator: "+") {
    switch part {
    case "cmd", "command": f.insert(.maskCommand)
    case "opt", "option", "alt": f.insert(.maskAlternate)
    case "shift": f.insert(.maskShift)
    case "ctrl", "control": f.insert(.maskControl)
    default: break
    }
  }
  return f
}

func keyCode(for name: String) -> CGKeyCode? {
  switch name.lowercased() {
  case "return", "enter": return 36
  case "tab": return 48
  case "space": return 49
  case "delete", "backspace": return 51
  case "escape", "esc": return 53
  case "left": return 123
  case "right": return 124
  case "down": return 125
  case "up": return 126
  case "slash", "/": return 44
  case "a": return 0
  case "z": return 6
  default: return nil
  }
}

func sendKey(_ code: CGKeyCode, flags: CGEventFlags = []) {
  guard let down = CGEvent(keyboardEventSource: nil, virtualKey: code, keyDown: true),
        let up = CGEvent(keyboardEventSource: nil, virtualKey: code, keyDown: false) else { return }
  if !flags.isEmpty {
    down.flags = flags
    up.flags = flags
  }
  down.post(tap: .cghidEventTap)
  usleep(35_000)
  up.post(tap: .cghidEventTap)
}

func dumpAxTree(_ root: AXUIElement, maxDepth: Int = 18) -> String {
  var lines: [String] = []
  var count = 0
  func walk(_ el: AXUIElement, _ depth: Int) {
    if depth > maxDepth || count > 600 { return }
    count += 1
    let role = str(el, kAXRoleAttribute)
    let sub = str(el, kAXSubroleAttribute)
    let title = labelOf(el)
    let val = str(el, kAXValueAttribute).replacingOccurrences(of: "\n", with: " ").prefix(60)
    let acts = actions(el).joined(separator: ",")
    let indent = String(repeating: "  ", count: depth)
    lines.append("\(indent)\(role)\(sub.isEmpty ? "" : ":\(sub)") t=\(JSONQuote(title)) v=\(JSONQuote(String(val))) a=[\(acts)]")
    for c in kids(el) { walk(c, depth + 1) }
  }
  walk(root, 0)
  return lines.joined(separator: "\n")
}

func JSONQuote(_ s: String) -> String {
  let clean = s.replacingOccurrences(of: "\"", with: "'")
  return "\"\(clean)\""
}

/// Set text on a WKWebView input/textarea and trigger an input event by dispatching a tiny
/// space+backspace CGEvent when requested (needed for controls that validate on `input`).
func setText(_ el: AXUIElement, value: String, nudgeInput: Bool = false) {
  AXUIElementSetAttributeValue(el, kAXFocusedAttribute as CFString, kCFBooleanTrue)
  usleep(40_000)
  AXUIElementSetAttributeValue(el, kAXValueAttribute as CFString, value as CFString)
  usleep(60_000)
  if nudgeInput && !gNoFocus {
    // Send space then delete so DOM `input` listeners fire cleanly without changing text.
    if let downSp = CGEvent(keyboardEventSource: nil, virtualKey: 49, keyDown: true),
       let upSp = CGEvent(keyboardEventSource: nil, virtualKey: 49, keyDown: false),
       let downDel = CGEvent(keyboardEventSource: nil, virtualKey: 51, keyDown: true),
       let upDel = CGEvent(keyboardEventSource: nil, virtualKey: 51, keyDown: false) {
      downSp.post(tap: .cghidEventTap)
      upSp.post(tap: .cghidEventTap)
      usleep(25_000)
      downDel.post(tap: .cghidEventTap)
      upDel.post(tap: .cghidEventTap)
      usleep(40_000)
    }
  }
}

// ───────────────────────────────────────────────────────────────── dispatch

#if NO_FOCUS
gNoFocus = true
#endif

if ProcessInfo.processInfo.environment["LLMO_NO_FOCUS"] == "1" {
  gNoFocus = true
}

var rawArgs = Array(CommandLine.arguments.dropFirst())
var parsedArgs: [String] = []
var seenCmd = false
var allowFocusFlag = false

for arg in rawArgs {
  if !seenCmd {
    if arg == "--no-focus" {
      gNoFocus = true
      continue
    }
    if arg == "--allow-focus" {
      allowFocusFlag = true
      continue
    }
    if arg == "--no-retry" {
      gRetryEnabled = false
      continue
    }
    seenCmd = true
    parsedArgs.append(arg)
  } else {
    // Allow trailing --no-focus on non-free-text subcommands
    let currentCmd = parsedArgs[0]
    if arg == "--no-focus" && currentCmd != "type" && currentCmd != "ask" {
      gNoFocus = true
      continue
    }
    if arg == "--no-retry" && currentCmd != "type" && currentCmd != "ask" {
      gRetryEnabled = false
      continue
    }
    parsedArgs.append(arg)
  }
}

if allowFocusFlag && !isRunningInVM() {
  // Per safety policy, --allow-focus only overrides no-focus inside a VM.
  if ProcessInfo.processInfo.environment["LLMO_NO_FOCUS"] == "1" {
    gNoFocus = true
  }
} else if allowFocusFlag && isRunningInVM() {
  #if !NO_FOCUS
  gNoFocus = false
  #endif
}

let args = parsedArgs
guard let cmd = args.first else {
  die("usage: ax [--no-focus] <trusted|is-vm|windows|window-id|read|tree|dump-ax|dump-json|press|click-control|click-element|expand|expand-all|type|key|scroll|win-frame|ask|locate|poke> ...")
}

if cmd == "is-vm" {
  print(isRunningInVM() ? "1" : "0")
  exit(0)
}

if cmd == "trusted" {
  print(AXIsProcessTrusted() ? "true" : "false")
  exit(AXIsProcessTrusted() ? 0 : 2)
}

// Enforce --no-focus refusal before touching Accessibility or Office.
let focusStealingCommands: Set<String> = [
  "click-control", "click-element", "expand-all", "key", "poke", "scroll",
]
if focusStealingCommands.contains(cmd) {
  requireFocusAllowed(cmd)
}

if !AXIsProcessTrusted() {
  die("macOS Accessibility permission is not granted to this process (System Settings -> Privacy & Security -> Accessibility)")
}

guard args.count >= 2 else { die("missing app argument") }
let appArg = args[1]

switch cmd {
case "windows":
  let app = appElement(appArg)
  let wins = (attr(app, kAXWindowsAttribute) as? [AXUIElement]) ?? []
  var rows: [[String: Any]] = []
  for w in wins {
    let title = str(w, kAXTitleAttribute)
    let doc = normalizedDocumentName(w)
    let pane = findPane(w)
    var row: [String: Any] = ["title": title, "hasPane": pane != nil]
    if !doc.isEmpty { row["document"] = doc }
    if let p = pane {
      row["paneTitle"] = str(p, kAXTitleAttribute)
      row["paneUrl"] = str(p, "AXURL")
    }
    rows.append(row)
  }
  let data = try! JSONSerialization.data(withJSONObject: rows, options: [.prettyPrinted, .sortedKeys])
  print(String(data: data, encoding: .utf8)!)

case "window-id":
  let winName = args.count > 2 && !args[2].isEmpty ? args[2] : nil
  let wid = resolveWindowID(appArg, named: winName)
  print(wid)

case "read":
  let (_, pane) = targetPane(appArg, named: args.count > 2 ? args[2] : nil)
  print(collectText(pane).joined(separator: "\n"))

case "tree":
  let (_, pane) = targetPane(appArg, named: args.count > 2 ? args[2] : nil)
  print(collectControlsJSON(pane))

case "dump-ax":
  let (_, pane) = targetPane(appArg, named: args.count > 2 ? args[2] : nil)
  print(dumpAxTree(pane))

case "dump-json":
  let (_, pane) = targetPane(appArg, named: args.count > 2 ? args[2] : nil)
  print(dumpPaneJSON(pane, maxDepth: 40))

case "win-frame":
  let win = targetWindow(appArg, named: args.count > 2 ? args[2] : nil)
  guard let f = frameOf(win) else { die("no frame for window") }
  print("\(Int(f.origin.x)),\(Int(f.origin.y)),\(Int(f.size.width)),\(Int(f.size.height))")

case "click-control":
  requireFocusAllowed(cmd)
  guard args.count >= 3 else { die("usage: ax click-control <app> <label> [window] [mods]") }
  let label = args[2]
  let winName = args.count > 3 && !args[3].isEmpty ? args[3] : nil
  let mods = args.count > 4 ? parseFlags(args[4]) : []
  if let running = runningApp(appArg) { running.activate(options: []) }
  usleep(120_000)
  let (_, pane) = targetPane(appArg, named: winName)
  guard let el = findElement(pane, matching: label, roles: nil) else {
    die("no control matching '\(label)' in task pane")
  }
  guard let f = frameOf(el) else { die("no frame for '\(label)'") }
  cgClick(CGPoint(x: f.midX, y: f.midY), flags: mods)
  print("clicked \(labelOf(el).isEmpty ? label : labelOf(el)) at \(Int(f.midX)),\(Int(f.midY))")

case "click-element":
  requireFocusAllowed(cmd)
  guard args.count >= 3 else { die("usage: ax click-element <app> <title-or-substr> [doc-prefix]") }
  let target = args[2]
  let winName = args.count > 3 && !args[3].isEmpty ? args[3] : nil
  if let running = runningApp(appArg) { running.activate(options: []) }
  usleep(120_000)
  let (_, pane) = targetPane(appArg, named: winName)
  guard let el = findElement(pane, matching: target, roles: nil) else {
    die("no element matching '\(target)' in task pane")
  }
  if actions(el).contains("AXScrollToVisible") {
    AXUIElementPerformAction(el, "AXScrollToVisible" as CFString)
    usleep(60_000)
  }
  guard let f = frameOf(el), f.width > 0 && f.height > 0 else {
    die("no visible frame for '\(target)'")
  }
  cgClick(CGPoint(x: f.midX, y: f.midY))
  let shown = labelOf(el).isEmpty ? target : labelOf(el)
  print("clicked \(shown) at \(Int(f.midX)),\(Int(f.midY))")

case "expand-all":
  requireFocusAllowed(cmd)
  let winName = args.count > 2 && !args[2].isEmpty ? args[2] : nil
  let maxClicks = 40
  var attempted: Set<String> = []
  var opened = 0
  var remaining = 0

  if let running = runningApp(appArg) { running.activate(options: []) }
  usleep(100_000)

  for _ in 0..<maxClicks {
    let (_, pane) = targetPane(appArg, named: winName)
    let collapsed = collectCollapsedDisclosures(pane)
    guard let next = collapsed.first(where: { !attempted.contains($0.1) }) else {
      remaining = collapsed.count
      break
    }
    let (el, sig) = next
    attempted.insert(sig)
    if actions(el).contains("AXScrollToVisible") {
      AXUIElementPerformAction(el, "AXScrollToVisible" as CFString)
      usleep(60_000)
    }
    guard let f = frameOf(el), f.width > 0 && f.height > 0 else {
      continue
    }
    cgClick(CGPoint(x: f.midX, y: f.midY))
    usleep(180_000)
    opened += 1
    // Re-read pane on next iteration because opening a disclosure shifts subsequent frames.
  }

  let (_, finalPane) = targetPane(appArg, named: winName)
  remaining = collectCollapsedDisclosures(finalPane).count
  print("expanded \(opened) (remaining collapsed: \(remaining))")

case "expand":
  let match = args.count > 2 && !args[2].isEmpty ? args[2].lowercased() : ""
  let winName = args.count > 3 && !args[3].isEmpty ? args[3] : nil
  let (_, pane) = targetPane(appArg, named: winName)
  var matched = 0
  var opened = 0
  func matchesDrawer(_ combined: String) -> Bool {
    if match == "all" { return true }
    if !match.isEmpty { return combined.contains(match) }
    return combined.contains("office action") || combined.contains("thought") || combined.contains("failed") || combined.contains("applied")
  }
  func walkExpand(_ el: AXUIElement, _ depth: Int) {
    if depth > 40 { return }
    let role = str(el, kAXRoleAttribute)
    let sub = str(el, kAXSubroleAttribute)
    let isToggle = role == kAXDisclosureTriangleRole || sub == "AXSummary" || role == kAXButtonRole
    if isToggle {
      let own = allLabels(el).joined(separator: " ")
      let childText = kids(el).map { str($0, kAXValueAttribute) }.joined(separator: " ")
      let combined = (own + " " + childText).lowercased()
      if matchesDrawer(combined) {
        matched += 1
        if !isDisclosureOpen(el) {
          if actions(el).contains("AXScrollToVisible") {
            AXUIElementPerformAction(el, "AXScrollToVisible" as CFString)
            usleep(60_000)
          }
          _ = pressElement(el)
          usleep(120_000)
          if !gNoFocus && !isDisclosureOpen(el), let f = frameOf(el), f.width > 0 && f.height > 0 {
            if let running = runningApp(appArg) { running.activate(options: []) }
            usleep(80_000)
            cgClick(CGPoint(x: f.midX, y: f.midY))
            usleep(160_000)
          }
          if isDisclosureOpen(el) { opened += 1 }
        } else {
          opened += 1
        }
      }
    }
    for c in kids(el) { walkExpand(c, depth + 1) }
  }
  walkExpand(pane, 0)
  print("expanded \(opened)/\(matched)")

case "key":
  requireFocusAllowed(cmd)
  guard args.count >= 3 else { die("usage: ax key <app> <keyname> [mods] [window]") }
  let keyName = args[2]
  let mods = args.count > 3 ? parseFlags(args[3]) : []
  guard let code = keyCode(for: keyName) else { die("unknown key: \(keyName)") }
  if let running = runningApp(appArg) { running.activate(options: []) }
  usleep(100_000)
  sendKey(code, flags: mods)
  print("sent key \(keyName)")

case "scroll":
  requireFocusAllowed(cmd)
  guard args.count >= 3 else { die("usage: ax scroll <app> <up|down|top|bottom> [window]") }
  let dir = args[2].lowercased()
  let winName = args.count > 3 && !args[3].isEmpty ? args[3] : nil
  if let running = runningApp(appArg) { running.activate(options: []) }
  usleep(80_000)
  let (_, pane) = targetPane(appArg, named: winName)
  guard let f = frameOf(pane) else { die("no task pane frame") }
  let pt = CGPoint(x: f.midX, y: f.midY)
  if let move = CGEvent(mouseEventSource: nil, mouseType: .mouseMoved, mouseCursorPosition: pt, mouseButton: .left) {
    move.post(tap: .cghidEventTap)
  }
  usleep(50_000)
  let delta: Int32 = (dir == "up" || dir == "top") ? 8 : -8
  let repeats = (dir == "top" || dir == "bottom") ? 12 : 3
  for _ in 0..<repeats {
    if let ev = CGEvent(scrollWheelEvent2Source: nil, units: .line, wheelCount: 1, wheel1: delta, wheel2: 0, wheel3: 0) {
      ev.post(tap: .cghidEventTap)
      usleep(35_000)
    }
  }
  print("scrolled \(dir)")

case "press":
  guard args.count >= 3 else { die("usage: ax press <app> <label> [window]") }
  let label = args[2]
  let (_, pane) = targetPane(appArg, named: args.count > 3 ? args[3] : nil)
  let roles: Set<String> = [kAXButtonRole, kAXRadioButtonRole, kAXCheckBoxRole, kAXDisclosureTriangleRole, AXLinkRole, kAXPopUpButtonRole]
  guard let el = findElement(pane, matching: label, roles: roles) else {
    die("no control matching '\(label)' in task pane")
  }
  if !pressElement(el) { die("AXPress failed on '\(label)'") }
  print("pressed \(labelOf(el).isEmpty ? label : labelOf(el))")

case "type":
  guard args.count >= 3 else { die("usage: ax type <app> <text> [window] [field-hint]") }
  let text = args[2]
  let winName = args.count > 3 && !args[3].isEmpty ? args[3] : nil
  let hint = args.count > 4 && !args[4].isEmpty ? args[4] : nil
  let (_, pane) = targetPane(appArg, named: winName)
  let field: AXUIElement?
  if let h = hint {
    field = findElement(pane, matching: h, roles: [kAXTextFieldRole, kAXTextAreaRole])
  } else {
    field = findFirst(pane, where: { str($0, kAXRoleAttribute) == kAXTextAreaRole })
      ?? findFirst(pane, where: { str($0, kAXRoleAttribute) == kAXTextFieldRole })
  }
  guard let target = field else { die("no text field found in task pane") }
  setText(target, value: text, nudgeInput: !gNoFocus)
  print("typed \(text.count) chars")

case "ask":
  guard args.count >= 3 else { die("usage: ax ask <app> <prompt> [window]") }
  let prompt = args[2]
  let (_, pane) = targetPane(appArg, named: args.count > 3 ? args[3] : nil)
  guard let composer = findFirst(pane, where: { str($0, kAXRoleAttribute) == kAXTextAreaRole }) else {
    die("no composer textarea found in task pane")
  }
  setText(composer, value: prompt, nudgeInput: false)
  guard let sendBtn = findElement(pane, matching: "Send", roles: [kAXButtonRole]) else {
    die("no Send button found in task pane")
  }
  if boolAttr(sendBtn, kAXEnabledAttribute) == false {
    die("Send button is disabled (is llm-office configured or currently streaming?)")
  }
  if !pressElement(sendBtn) { die("failed to press Send") }
  print("sent")

case "locate":
  guard args.count >= 3 else { die("usage: ax locate <app> <label> [window]") }
  let label = args[2]
  let win = targetWindow(appArg, named: args.count > 3 ? args[3] : nil)
  guard let el = findElement(win, matching: label, roles: nil, maxDepth: 20) else {
    die("not found: \(label)")
  }
  guard let f = frameOf(el) else { die("no frame for \(label)") }
  print("\(Int(f.midX)) \(Int(f.midY))")

case "poke":
  requireFocusAllowed(cmd)
  guard args.count >= 3 else { die("usage: ax poke <app> <label> [window]") }
  let label = args[2]
  let win = targetWindow(appArg, named: args.count > 3 ? args[3] : nil)
  let roles: Set<String> = [kAXButtonRole, kAXRadioButtonRole, kAXMenuButtonRole, kAXPopUpButtonRole, kAXCheckBoxRole]
  guard let el = findElement(win, matching: label, roles: roles, maxDepth: 20) else {
    die("not found in window chrome: \(label)")
  }
  if !pressElement(el) { die("AXPress failed on chrome control '\(label)'") }
  print("poked \(labelOf(el).isEmpty ? label : labelOf(el))")

default:
  die("unknown command: \(cmd)")
}
