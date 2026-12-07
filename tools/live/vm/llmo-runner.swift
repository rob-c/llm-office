// Signed in-guest LaunchAgent runner for llm-office live testing (CLAUDETESTPLAN.md §8.3, §17.2).
// Holds Accessibility, Automation, and Screen Recording privacy grants in the guest Aqua GUI
// session and propagates them to spawned child processes.
//
// Compile inside the golden guest image (once):
//   swiftc -O tools/live/vm/llmo-runner.swift -o /Users/admin/llmo/bin/llmo-runner
//   codesign -s - --identifier com.llmoffice.livetest.runner /Users/admin/llmo/bin/llmo-runner

import Foundation
import Darwin

let guestRoot = "/Users/admin/llmo"
let guestMarkerPath = "\(guestRoot)/.guest-marker"
let spoolInDir = "\(guestRoot)/spool/in"
let spoolRunningDir = "\(guestRoot)/spool/running"
let resultsRootDir = "\(guestRoot)/results"
let guestRunScript = "\(guestRoot)/repo/tools/live/vm/guest-run.mjs"
let defaultJobTimeoutSec: TimeInterval = 7200
let heartbeatIntervalSec: TimeInterval = 10

func isoNow() -> String {
    let formatter = ISO8601DateFormatter()
    formatter.formatOptions = [.withInternetDateTime]
    return formatter.string(from: Date())
}

func logErr(_ message: String) {
    let line = "[\(isoNow())] llmo-runner: \(message)\n"
    if let data = line.data(using: .utf8) {
        FileHandle.standardError.write(data)
    }
}

func appendLine(_ line: String, to path: String) {
    let fm = FileManager.default
    let dir = (path as NSString).deletingLastPathComponent
    try? fm.createDirectory(atPath: dir, withIntermediateDirectories: true)
    let data = Data((line + "\n").utf8)
    if fm.fileExists(atPath: path), let fh = FileHandle(forWritingAtPath: path) {
        fh.seekToEndOfFile()
        fh.write(data)
        try? fh.close()
    } else {
        fm.createFile(atPath: path, contents: data)
    }
}

func isRunningInVirtualMachine() -> Bool {
    var value: Int32 = 0
    var size = MemoryLayout<Int32>.size
    let rc = sysctlbyname("kern.hv_vmm_present", &value, &size, nil, 0)
    return rc == 0 && value == 1
}

func assertGuestEnvironment() {
    guard isRunningInVirtualMachine() else {
        logErr("REFUSED: kern.hv_vmm_present != 1. llmo-runner only executes inside a macOS VM guest.")
        exit(77)
    }
    guard FileManager.default.fileExists(atPath: guestMarkerPath) else {
        logErr("REFUSED: missing \(guestMarkerPath). Refusing to run outside a provisioned golden guest.")
        exit(78)
    }
}

struct JobMetadata {
    let id: String
    let timeoutSec: TimeInterval
}

func parseJobMetadata(at path: String) -> JobMetadata {
    let fallbackId = ((path as NSString).lastPathComponent as NSString).deletingPathExtension
    guard let data = FileManager.default.contents(atPath: path),
          let obj = try? JSONSerialization.jsonObject(with: data) as? [String: Any] else {
        return JobMetadata(id: fallbackId, timeoutSec: defaultJobTimeoutSec)
    }
    let id = (obj["id"] as? String)?.trimmingCharacters(in: .whitespacesAndNewlines)
    let timeouts = obj["timeouts"] as? [String: Any]
    let jobSec = (timeouts?["jobSec"] as? NSNumber)?.doubleValue ?? defaultJobTimeoutSec
    return JobMetadata(
        id: (id?.isEmpty == false) ? id! : fallbackId,
        timeoutSec: jobSec > 0 ? jobSec : defaultJobTimeoutSec
    )
}

func resolveNodeExecutable() -> String {
    let candidates = [
        "/opt/homebrew/bin/node",
        "/usr/local/bin/node",
        "/usr/bin/node",
    ]
    let fm = FileManager.default
    for path in candidates where fm.isExecutableFile(atPath: path) {
        return path
    }
    return "/usr/bin/env"
}

func oldestPendingJob() -> String? {
    let fm = FileManager.default
    guard let entries = try? fm.contentsOfDirectory(atPath: spoolInDir) else {
        return nil
    }
    let jsonPaths = entries
        .filter { $0.hasSuffix(".json") }
        .map { "\(spoolInDir)/\($0)" }
    let sorted = jsonPaths.sorted { a, b in
        let aDate = (try? fm.attributesOfItem(atPath: a)[.modificationDate] as? Date) ?? Date.distantFuture
        let bDate = (try? fm.attributesOfItem(atPath: b)[.modificationDate] as? Date) ?? Date.distantFuture
        if aDate != bDate { return aDate < bDate }
        return a < b
    }
    return sorted.first
}

func killProcessTree(pid: pid_t) {
    guard pid > 0 else { return }
    // Terminate process group first, then direct pid as fallback.
    _ = kill(-pid, SIGTERM)
    _ = kill(pid, SIGTERM)
    Thread.sleep(forTimeInterval: 2.0)
    _ = kill(-pid, SIGKILL)
    _ = kill(pid, SIGKILL)
}

func writeMarker(dir: String, name: String, payload: [String: Any]) {
    let markerPath = "\(dir)/\(name)"
    if let data = try? JSONSerialization.data(withJSONObject: payload, options: [.prettyPrinted, .sortedKeys]),
       let text = String(data: data, encoding: .utf8) {
        try? text.write(toFile: markerPath, atomically: true, encoding: .utf8)
    } else {
        try? "\(isoNow())\n".write(toFile: markerPath, atomically: true, encoding: .utf8)
    }
}

func runSingleJob(at inPath: String) {
    let fm = FileManager.default
    try? fm.createDirectory(atPath: spoolRunningDir, withIntermediateDirectories: true)

    let filename = (inPath as NSString).lastPathComponent
    let runningPath = "\(spoolRunningDir)/\(filename)"
    do {
        if fm.fileExists(atPath: runningPath) {
            try fm.removeItem(atPath: runningPath)
        }
        try fm.moveItem(atPath: inPath, toPath: runningPath)
    } catch {
        logErr("Failed to claim job \(inPath): \(error)")
        return
    }

    let meta = parseJobMetadata(at: runningPath)
    let jobResultDir = "\(resultsRootDir)/\(meta.id)"
    let progressLog = "\(jobResultDir)/progress.log"
    try? fm.createDirectory(atPath: jobResultDir, withIntermediateDirectories: true)

    let nodeBin = resolveNodeExecutable()
    let proc = Process()
    proc.executableURL = URL(fileURLWithPath: nodeBin)
    if nodeBin == "/usr/bin/env" {
        proc.arguments = ["node", guestRunScript, runningPath]
    } else {
        proc.arguments = [guestRunScript, runningPath]
    }
    proc.currentDirectoryURL = URL(fileURLWithPath: "\(guestRoot)/repo")

    let start = Date()
    appendLine("[\(isoNow())] START job=\(meta.id) timeoutSec=\(Int(meta.timeoutSec))", to: progressLog)

    do {
        try proc.run()
    } catch {
        let reason = "Failed to spawn guest-run.mjs: \(error)"
        appendLine("[\(isoNow())] ERROR \(reason)", to: progressLog)
        writeMarker(dir: jobResultDir, name: "FAILED", payload: [
            "id": meta.id,
            "reason": reason,
            "finishedAt": isoNow(),
        ])
        try? fm.removeItem(atPath: runningPath)
        return
    }

    let childPid = proc.processIdentifier
    _ = setpgid(childPid, childPid)

    var timedOut = false
    var nextHeartbeat = Date().addingTimeInterval(heartbeatIntervalSec)

    while proc.isRunning {
        let now = Date()
        let elapsed = now.timeIntervalSince(start)
        if elapsed >= meta.timeoutSec {
            timedOut = true
            appendLine("[\(isoNow())] TIMEOUT job=\(meta.id) elapsedSec=\(Int(elapsed)) pid=\(childPid)", to: progressLog)
            killProcessTree(pid: childPid)
            break
        }
        if now >= nextHeartbeat {
            appendLine("[\(isoNow())] HEARTBEAT job=\(meta.id) elapsedSec=\(Int(elapsed)) pid=\(childPid)", to: progressLog)
            nextHeartbeat = now.addingTimeInterval(heartbeatIntervalSec)
        }
        Thread.sleep(forTimeInterval: 0.5)
    }

    proc.waitUntilExit()
    let elapsedSec = Int(Date().timeIntervalSince(start))
    let donePath = "\(jobResultDir)/DONE"
    let failedPath = "\(jobResultDir)/FAILED"

    if timedOut {
        writeMarker(dir: jobResultDir, name: "FAILED", payload: [
            "id": meta.id,
            "reason": "Wall-clock timeout exceeded (\(Int(meta.timeoutSec))s)",
            "elapsedSec": elapsedSec,
            "finishedAt": isoNow(),
        ])
    } else if proc.terminationStatus == 0 {
        if !fm.fileExists(atPath: donePath) && !fm.fileExists(atPath: failedPath) {
            writeMarker(dir: jobResultDir, name: "DONE", payload: [
                "id": meta.id,
                "elapsedSec": elapsedSec,
                "finishedAt": isoNow(),
            ])
        }
        appendLine("[\(isoNow())] DONE job=\(meta.id) elapsedSec=\(elapsedSec)", to: progressLog)
    } else {
        if !fm.fileExists(atPath: failedPath) {
            writeMarker(dir: jobResultDir, name: "FAILED", payload: [
                "id": meta.id,
                "reason": "guest-run.mjs exited with status \(proc.terminationStatus)",
                "exitCode": proc.terminationStatus,
                "elapsedSec": elapsedSec,
                "finishedAt": isoNow(),
            ])
        }
        appendLine("[\(isoNow())] FAILED job=\(meta.id) exitCode=\(proc.terminationStatus) elapsedSec=\(elapsedSec)", to: progressLog)
    }

    try? fm.removeItem(atPath: runningPath)
}

assertGuestEnvironment()

while let nextJob = oldestPendingJob() {
    runSingleJob(at: nextJob)
}
