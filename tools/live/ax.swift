// Direct macOS Accessibility driver for the llm-office task pane inside Office apps.
//
// Walks the AXUIElement tree of Microsoft Excel, Word, PowerPoint, or Outlook directly
// via ApplicationServices (much faster and more reliable than System Events AppleScript
// when inspecting WKWebView content inside AXWebArea).
//
// Usage:
//   ax trusted
//   ax windows       <app>
//   ax read          <app> [window]
//   ax tree          <app> [window]
//   ax dump-ax       <app> [window]
//   ax press         <app> <label> [window]
//   ax click-control <app> <label> [window] [mods]
//   ax expand        <app> [match] [window]
//   ax type          <app> <text> [window] [field-hint]
//   ax key           <app> <keyname> [mods] [window]
//   ax scroll        <app> <up|down|top|bottom> [window]
//   ax win-frame     <app> [window]
//   ax ask           <app> <prompt> [window]
//   ax locate        <app> <label> [window]
//   ax poke          <app> <label> [window]

import AppKit
import ApplicationServices
import Foundation

// ───────────────────────────────────────────────────────────────── AX helpers

let AXLinkRole = "AXLink"

func attr(_ el: AXUIElement, _ name: String) -> AnyObject? {
  var value: AnyObject?
  return AXUIElementCopyAttributeValue(el, name as CFString, &value) == .success ? value : nil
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
  guard AXUIElementCopyActionNames(el, &names) == .success, let list = names as? [String] else {
    return []
  }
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

func die(_ msg: String) -> Never {
  FileHandle.standardError.write(Data((msg + "\n").utf8))
  exit(1)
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
  guard let app = runningApp(rawName) else { die("not running: \(resolveAppName(rawName))") }
  return AXUIElementCreateApplication(app.processIdentifier)
}

func targetWindow(_ rawApp: String, named: String?) -> AXUIElement {
  let app = appElement(rawApp)
  let wins = (attr(app, kAXWindowsAttribute) as? [AXUIElement]) ?? []
  if let name = named, !name.isEmpty {
    if let exact = wins.first(where: { str($0, kAXTitleAttribute) == name }) { return exact }
    if let partial = wins.first(where: { str($0, kAXTitleAttribute).localizedCaseInsensitiveContains(name) }) {
      return partial
    }
    let names = wins.map { str($0, kAXTitleAttribute) }.joined(separator: ", ")
    die("no window matching '\(name)' in \(resolveAppName(rawApp)) (open: \(names))")
  }
  if let w = wins.first(where: { findWebAreas($0).first != nil }) { return w }
  if let w = wins.first { return w }
  die("no open windows in \(resolveAppName(rawApp))")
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
          let open = (boolAttr(el, kAXExpandedAttribute) == true) || ((val as? NSNumber)?.intValue == 1)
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

/// Find interactive element matching label (exact match first, then case-insensitive substring).
func findElement(_ root: AXUIElement, matching target: String, roles: Set<String>?, maxDepth: Int = 35) -> AXUIElement? {
  var exact: AXUIElement? = nil
  var partial: AXUIElement? = nil
  let needle = target.trimmingCharacters(in: .whitespacesAndNewlines).lowercased()

  func walk(_ el: AXUIElement, _ depth: Int) {
    if depth > maxDepth || exact != nil { return }
    let role = str(el, kAXRoleAttribute)
    let roleOk = roles == nil || roles!.contains(role)
    if roleOk {
      var candidates = allLabels(el)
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

func findFirst(_ root: AXUIElement, where pred: (AXUIElement) -> Bool, maxDepth: Int = 35) -> AXUIElement? {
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

func pressElement(_ el: AXUIElement) -> Bool {
  let acts = actions(el)
  if acts.contains(kAXPressAction) {
    return AXUIElementPerformAction(el, kAXPressAction as CFString) == .success
  }
  if acts.contains("AXConfirm") {
    return AXUIElementPerformAction(el, "AXConfirm" as CFString) == .success
  }
  return AXUIElementPerformAction(el, kAXPressAction as CFString) == .success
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
  if nudgeInput {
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

let args = Array(CommandLine.arguments.dropFirst())
guard let cmd = args.first else {
  die("usage: ax <trusted|windows|read|tree|press|type|ask|locate|poke> ...")
}

if cmd == "trusted" {
  print(AXIsProcessTrusted() ? "true" : "false")
  exit(AXIsProcessTrusted() ? 0 : 2)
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
    let pane = findPane(w)
    var row: [String: Any] = ["title": title, "hasPane": pane != nil]
    if let p = pane {
      row["paneTitle"] = str(p, kAXTitleAttribute)
      row["paneUrl"] = str(p, "AXURL")
    }
    rows.append(row)
  }
  let data = try! JSONSerialization.data(withJSONObject: rows, options: [.prettyPrinted, .sortedKeys])
  print(String(data: data, encoding: .utf8)!)

case "read":
  let win = targetWindow(appArg, named: args.count > 2 ? args[2] : nil)
  guard let pane = findPane(win) else { die("no task pane (AXWebArea) open in \(resolveAppName(appArg))") }
  print(collectText(pane).joined(separator: "\n"))

case "tree":
  let win = targetWindow(appArg, named: args.count > 2 ? args[2] : nil)
  guard let pane = findPane(win) else { die("no task pane (AXWebArea) open in \(resolveAppName(appArg))") }
  print(collectControlsJSON(pane))

case "dump-ax":
  let win = targetWindow(appArg, named: args.count > 2 ? args[2] : nil)
  guard let pane = findPane(win) else { die("no task pane (AXWebArea) open in \(resolveAppName(appArg))") }
  print(dumpAxTree(pane))

case "win-frame":
  let win = targetWindow(appArg, named: args.count > 2 ? args[2] : nil)
  guard let f = frameOf(win) else { die("no frame for window") }
  print("\(Int(f.origin.x)),\(Int(f.origin.y)),\(Int(f.size.width)),\(Int(f.size.height))")

case "click-control":
  guard args.count >= 3 else { die("usage: ax click-control <app> <label> [window] [mods]") }
  let label = args[2]
  let winName = args.count > 3 && !args[3].isEmpty ? args[3] : nil
  let mods = args.count > 4 ? parseFlags(args[4]) : []
  if let running = runningApp(appArg) { running.activate(options: []) }
  usleep(120_000)
  let win = targetWindow(appArg, named: winName)
  guard let pane = findPane(win) else { die("no task pane open in \(resolveAppName(appArg))") }
  guard let el = findElement(pane, matching: label, roles: nil) else {
    die("no control matching '\(label)' in task pane")
  }
  guard let f = frameOf(el) else { die("no frame for '\(label)'") }
  cgClick(CGPoint(x: f.midX, y: f.midY), flags: mods)
  print("clicked \(labelOf(el).isEmpty ? label : labelOf(el)) at \(Int(f.midX)),\(Int(f.midY))")

case "expand":
  let match = args.count > 2 && !args[2].isEmpty ? args[2].lowercased() : ""
  let winName = args.count > 3 && !args[3].isEmpty ? args[3] : nil
  let win = targetWindow(appArg, named: winName)
  guard let pane = findPane(win) else { die("no task pane open in \(resolveAppName(appArg))") }
  var matched = 0
  var opened = 0
  func matchesDrawer(_ combined: String) -> Bool {
    if match == "all" { return true }
    if !match.isEmpty { return combined.contains(match) }
    return combined.contains("office action") || combined.contains("thought") || combined.contains("failed") || combined.contains("applied")
  }
  func isOpen(_ el: AXUIElement) -> Bool {
    return (boolAttr(el, kAXExpandedAttribute) == true) || ((attr(el, kAXValueAttribute) as? NSNumber)?.intValue == 1)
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
        if !isOpen(el) {
          if actions(el).contains("AXScrollToVisible") {
            AXUIElementPerformAction(el, "AXScrollToVisible" as CFString)
            usleep(60_000)
          }
          _ = pressElement(el)
          usleep(120_000)
          if !isOpen(el), let f = frameOf(el), f.width > 0 && f.height > 0 {
            if let running = runningApp(appArg) { running.activate(options: []) }
            usleep(80_000)
            cgClick(CGPoint(x: f.midX, y: f.midY))
            usleep(160_000)
          }
          if isOpen(el) { opened += 1 }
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
  guard args.count >= 3 else { die("usage: ax key <app> <keyname> [mods] [window]") }
  let keyName = args[2]
  let mods = args.count > 3 ? parseFlags(args[3]) : []
  guard let code = keyCode(for: keyName) else { die("unknown key: \(keyName)") }
  if let running = runningApp(appArg) { running.activate(options: []) }
  usleep(100_000)
  sendKey(code, flags: mods)
  print("sent key \(keyName)")

case "scroll":
  guard args.count >= 3 else { die("usage: ax scroll <app> <up|down|top|bottom> [window]") }
  let dir = args[2].lowercased()
  let winName = args.count > 3 && !args[3].isEmpty ? args[3] : nil
  if let running = runningApp(appArg) { running.activate(options: []) }
  usleep(80_000)
  let win = targetWindow(appArg, named: winName)
  guard let pane = findPane(win), let f = frameOf(pane) else { die("no task pane frame") }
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
  let win = targetWindow(appArg, named: args.count > 3 ? args[3] : nil)
  guard let pane = findPane(win) else { die("no task pane open in \(resolveAppName(appArg))") }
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
  let win = targetWindow(appArg, named: winName)
  guard let pane = findPane(win) else { die("no task pane open in \(resolveAppName(appArg))") }
  let field: AXUIElement?
  if let h = hint {
    field = findElement(pane, matching: h, roles: [kAXTextFieldRole, kAXTextAreaRole])
  } else {
    field = findFirst(pane, where: { str($0, kAXRoleAttribute) == kAXTextAreaRole })
      ?? findFirst(pane, where: { str($0, kAXRoleAttribute) == kAXTextFieldRole })
  }
  guard let target = field else { die("no text field found in task pane") }
  setText(target, value: text, nudgeInput: true)
  print("typed \(text.count) chars")

case "ask":
  guard args.count >= 3 else { die("usage: ax ask <app> <prompt> [window]") }
  let prompt = args[2]
  let win = targetWindow(appArg, named: args.count > 3 ? args[3] : nil)
  guard let pane = findPane(win) else { die("no task pane open in \(resolveAppName(appArg))") }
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
