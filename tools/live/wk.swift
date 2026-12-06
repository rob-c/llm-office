// Off-screen macOS WKWebView probe for llm-office.
//
// Loads a URL in the exact WebKit engine macOS Microsoft Office embeds, injects a
// document-start observer that records CSP violations, script errors, unhandled
// rejections, console output, and network calls, optionally stubs Office.js, runs
// an async JavaScript driver body, and writes a JSON report to `job.out`.
//
// Usage:
//   wk <job.json>

import AppKit
import Foundation
import WebKit

struct Job: Decodable {
  let url: String
  let out: String
  let host: String?
  let driver: String?
  let timeoutMs: Int?
  let settleMs: Int?
  let blockOfficeJs: Bool?
  let allowSelfSignedLocalhost: Bool?
  let waitForUrlContains: String?
  let label: String?
}

struct Report: Encodable {
  let status: String
  let note: String?
  let finalUrl: String?
  let result: String?
  let events: [String]
}

// Document-start observer injected before any page script runs.
let observerScript = #"""
(() => {
  if (globalThis.__llmOfficeProbeHooked) return;
  globalThis.__llmOfficeProbeHooked = true;
  const emit = (obj) => {
    try {
      window.webkit.messageHandlers.probe.postMessage(JSON.stringify(obj));
    } catch {}
  };
  emit({ kind: "hook", url: location.href });

  document.addEventListener("securitypolicyviolation", (e) => {
    emit({
      kind: "csp",
      directive: e.effectiveDirective || e.violatedDirective || "",
      blocked: e.blockedURI || "",
      source: e.sourceFile || "",
      line: e.lineNumber || 0,
    });
  });

  window.addEventListener("error", (e) => {
    const target = e.target;
    if (target && target !== window) {
      emit({
        kind: "resource-error",
        tag: target.tagName || "",
        url: target.src || target.href || "",
      });
      return;
    }
    emit({
      kind: "error",
      message: e.message || String(e.error || ""),
      url: e.filename || "",
      line: e.lineno || 0,
    });
  }, true);

  window.addEventListener("unhandledrejection", (e) => {
    emit({
      kind: "rejection",
      message: e.reason && e.reason.message ? e.reason.message : String(e.reason || ""),
    });
  });

  for (const level of ["error", "warn"]) {
    const orig = console[level];
    console[level] = function(...args) {
      emit({
        kind: "console",
        level,
        text: args.map((a) => (typeof a === "string" ? a : (() => { try { return JSON.stringify(a); } catch { return String(a); } })())).join(" "),
      });
      return orig.apply(this, args);
    };
  }

  // Record every fetch / XHR / sendBeacon / WebSocket attempt before Network Guard wraps them
  const origFetch = globalThis.fetch;
  if (typeof origFetch === "function") {
    globalThis.fetch = function(input, init) {
      const url = typeof input === "string" ? input : (input && input.url) || String(input);
      emit({ kind: "request", via: "fetch", url, method: (init && init.method) || "GET" });
      return origFetch.apply(this, arguments);
    };
  }
  const origOpen = XMLHttpRequest.prototype.open;
  XMLHttpRequest.prototype.open = function(method, url) {
    emit({ kind: "request", via: "xhr", url: String(url), method: String(method || "GET") });
    return origOpen.apply(this, arguments);
  };
  if (navigator.sendBeacon) {
    const origBeacon = navigator.sendBeacon.bind(navigator);
    navigator.sendBeacon = function(url, data) {
      emit({ kind: "request", via: "beacon", url: String(url), method: "POST" });
      return origBeacon(url, data);
    };
  }
})();
"""#

final class Runner: NSObject, WKNavigationDelegate, WKScriptMessageHandler, WKUIDelegate {
  let job: Job
  let webView: WKWebView
  var events: [String] = []
  var finished = false
  var driverStarted = false
  var timer: Timer?

  init(job: Job) {
    self.job = job
    let cfg = WKWebViewConfiguration()
    cfg.websiteDataStore = WKWebsiteDataStore.nonPersistent()
    let ucc = WKUserContentController()
    ucc.addUserScript(WKUserScript(source: observerScript, injectionTime: .atDocumentStart, forMainFrameOnly: false))
    if let hostScript = job.host, !hostScript.isEmpty {
      ucc.addUserScript(WKUserScript(source: hostScript, injectionTime: .atDocumentStart, forMainFrameOnly: true))
    }
    cfg.userContentController = ucc
    self.webView = WKWebView(frame: NSRect(x: 0, y: 0, width: 420, height: 820), configuration: cfg)
    super.init()
    ucc.add(self, name: "probe")
    webView.navigationDelegate = self
    webView.uiDelegate = self
  }

  func start() {
    let timeoutSec = Double(job.timeoutMs ?? 25_000) / 1000.0
    timer = Timer.scheduledTimer(withTimeInterval: timeoutSec, repeats: false) { [weak self] _ in
      self?.finish(status: "timeout", note: "timed out after \(self?.job.timeoutMs ?? 25_000)ms", result: nil, code: 3)
    }

    let loadPage = {
      guard let url = URL(string: self.job.url) else {
        self.finish(status: "error", note: "invalid URL: \(self.job.url)", result: nil, code: 2)
        return
      }
      self.webView.load(URLRequest(url: url, cachePolicy: .reloadIgnoringLocalAndRemoteCacheData, timeoutInterval: timeoutSec))
    }

    if job.blockOfficeJs == true {
      let rules = """
      [{
        "trigger": { "url-filter": "^https://appsforoffice\\\\.microsoft\\\\.com/.*" },
        "action": { "type": "block" }
      }]
      """
      WKContentRuleListStore.default()?.compileContentRuleList(forIdentifier: "llm-office-block-officejs", encodedContentRuleList: rules) { list, _ in
        if let list = list {
          self.webView.configuration.userContentController.add(list)
        }
        loadPage()
      }
    } else {
      loadPage()
    }
  }

  func record(_ dict: [String: Any]) {
    if let data = try? JSONSerialization.data(withJSONObject: dict),
       let text = String(data: data, encoding: .utf8) {
      events.append(text)
    }
  }

  func userContentController(_ userContentController: WKUserContentController, didReceive message: WKScriptMessage) {
    if let s = message.body as? String {
      events.append(s)
    }
  }

  func webView(_ webView: WKWebView, decidePolicyFor navigationAction: WKNavigationAction, decisionHandler: @escaping (WKNavigationActionPolicy) -> Void) {
    let urlStr = navigationAction.request.url?.absoluteString ?? ""
    record(["kind": "navigation", "url": urlStr, "mainFrame": navigationAction.targetFrame?.isMainFrame ?? false])
    decisionHandler(.allow)
  }

  func webView(_ webView: WKWebView, didReceive challenge: URLAuthenticationChallenge, completionHandler: @escaping (URLSession.AuthChallengeDisposition, URLCredential?) -> Void) {
    let host = challenge.protectionSpace.host
    if job.allowSelfSignedLocalhost != false,
       challenge.protectionSpace.authenticationMethod == NSURLAuthenticationMethodServerTrust,
       (host == "127.0.0.1" || host == "localhost"),
       let trust = challenge.protectionSpace.serverTrust {
      completionHandler(.useCredential, URLCredential(trust: trust))
      return
    }
    completionHandler(.performDefaultHandling, nil)
  }

  func webView(_ webView: WKWebView, createWebViewWith configuration: WKWebViewConfiguration, for navigationAction: WKNavigationAction, windowFeatures: WKWindowFeatures) -> WKWebView? {
    record(["kind": "popup", "url": navigationAction.request.url?.absoluteString ?? ""])
    return nil
  }

  func webView(_ webView: WKWebView, didFail navigation: WKNavigation!, withError error: Error) {
    let ns = error as NSError
    if ns.domain == NSURLErrorDomain && ns.code == NSURLErrorCancelled { return }
    record(["kind": "nav-error", "message": error.localizedDescription])
    finish(status: "nav-error", note: error.localizedDescription, result: nil, code: 2)
  }

  func webView(_ webView: WKWebView, didFailProvisionalNavigation navigation: WKNavigation!, withError error: Error) {
    let ns = error as NSError
    if ns.domain == NSURLErrorDomain && ns.code == NSURLErrorCancelled { return }
    record(["kind": "nav-error", "message": error.localizedDescription])
    finish(status: "nav-error", note: error.localizedDescription, result: nil, code: 2)
  }

  func webView(_ webView: WKWebView, didFinish navigation: WKNavigation!) {
    if driverStarted { return }
    if let want = job.waitForUrlContains, !want.isEmpty {
      let cur = webView.url?.absoluteString ?? ""
      if !cur.contains(want) { return }
    }
    let settleSec = Double(job.settleMs ?? 150) / 1000.0
    DispatchQueue.main.asyncAfter(deadline: .now() + settleSec) { [weak self] in
      guard let self = self, !self.finished else { return }
      // If a synchronous redirect just started another navigation, wait for that one to finish.
      if self.webView.isLoading { return }
      self.driverStarted = true
      guard let driver = self.job.driver, !driver.isEmpty else {
        self.finish(status: "ok", note: nil, result: nil, code: 0)
        return
      }
      self.webView.callAsyncJavaScript(driver, arguments: [:], in: nil, in: .page) { res in
        switch res {
        case .success(let val):
          let text: String?
          if let s = val as? String {
            text = s
          } else if JSONSerialization.isValidJSONObject(val),
                    let data = try? JSONSerialization.data(withJSONObject: val),
                    let s = String(data: data, encoding: .utf8) {
            text = s
          } else {
            text = String(describing: val)
          }
          self.finish(status: "ok", note: nil, result: text, code: 0)
        case .failure(let err):
          let ns = err as NSError
          let jsMsg = ns.userInfo["WKJavaScriptExceptionMessage"] as? String
          let detail = jsMsg != nil ? "\(err.localizedDescription): \(jsMsg!)" : err.localizedDescription
          self.finish(status: "driver-error", note: detail, result: nil, code: 1)
        }
      }
    }
  }

  func finish(status: String, note: String?, result: String?, code: Int32) {
    if finished { return }
    finished = true
    timer?.invalidate()
    let rep = Report(
      status: status,
      note: note,
      finalUrl: webView.url?.absoluteString,
      result: result,
      events: events
    )
    if let data = try? JSONEncoder().encode(rep) {
      try? data.write(to: URL(fileURLWithPath: job.out))
    }
    exit(code)
  }
}

guard CommandLine.arguments.count >= 2 else {
  FileHandle.standardError.write(Data("usage: wk <job.json>\n".utf8))
  exit(2)
}

let jobData = try Data(contentsOf: URL(fileURLWithPath: CommandLine.arguments[1]))
let job = try JSONDecoder().decode(Job.self, from: jobData)

let app = NSApplication.shared
app.setActivationPolicy(.prohibited)
let runner = Runner(job: job)
runner.start()
app.run()
