import Foundation
import SwiftUI

private let field = "\u{1F}"
private let row = "\u{1E}"

struct TransferSnapshot {
    let summary: String
    let manifest: String

    init(_ output: String) throws {
        guard let boundary = output.range(of: row), boundary.lowerBound != output.startIndex,
              boundary.upperBound != output.endIndex else {
            throw ArchiveError(message: "Could not capture the preview snapshot.")
        }
        summary = String(output[..<boundary.lowerBound])
        manifest = String(output[boundary.upperBound...])
    }
}

enum SnapshotLimit {
    case total
    case branches(routes: [String], quotas: [String])
}

struct MassTransfer: Codable {
    static let batchSize = 50
    static let maxMessages = 100_000
    // Optional fields allow a v2.18 checkpoint to be loaded and upgraded.
    var mode: String?
    var runID: UUID?
    let identity: String
    let folders: [String]
    let items: [Item]
    let destination: String
    var position = 0
    var moved = 0
    var skipped = 0
    var uncertain = 0
    var pending = 0

    struct Item: Codable {
        let folder: Int
        let id: String
        let sent: String
    }

    init(manifest: String, count: Int, destination: String, backend: ArchiveBackend,
         previewCount: Int? = nil, limit: SnapshotLimit = .total) throws {
        guard (1...Self.maxMessages).contains(count) else { throw Self.invalid }
        mode = backend == .local ? "local" : "structured"
        runID = UUID()
        var records = manifest.components(separatedBy: row)
        guard !records.isEmpty else { throw Self.invalid }
        identity = records.removeFirst()
        guard identity.components(separatedBy: field).count == 6 else { throw Self.invalid }
        var folders: [String] = []
        var items: [Item] = []
        for record in records {
            let cells = record.components(separatedBy: field)
            switch cells.first {
            case "F" where cells.count >= 3:
                folders.append(cells.dropFirst().joined(separator: field))
            case "M" where cells.count == 4:
                guard let folder = Int(cells[1]), folder > 0, folder <= folders.count,
                      Int(cells[2]) != nil, ["0", "1"].contains(cells[3]) else { throw Self.invalid }
                items.append(Item(folder: folder, id: cells[2], sent: cells[3]))
            default: throw Self.invalid
            }
        }
        guard items.count == (previewCount ?? count) else { throw Self.invalid }
        switch limit {
        case .total:
            items = Array(items.prefix(count))
        case let .branches(routes, quotas):
            // Default Inbox is the only branch when nothing was explicitly selected.
            if routes.isEmpty {
                guard quotas.count == 1 else { throw Self.invalid }
                items = Array(items.prefix(count))
            } else {
                guard routes.count == quotas.count, Set(routes).count == routes.count else { throw Self.invalid }
                var indices: [String: Int] = [:]
                for (index, route) in routes.enumerated() { indices[route] = index }
                var remaining = try quotas.map { quota -> Int in
                    if quota == "all" { return Int.max }
                    guard let value = Int(quota), value > 0 else { throw Self.invalid }
                    return value
                }
                let buckets = try folders.map { folder -> Int in
                    var path = String(folder.split(separator: field, maxSplits: 1)[0])
                    while indices[path] == nil {
                        guard let parent = path.lastIndex(of: ":") else { throw Self.invalid }
                        path = String(path[..<parent])
                    }
                    return indices[path]!
                }
                items = items.filter { item in
                    let bucket = buckets[item.folder - 1]
                    guard remaining[bucket] > 0 else { return false }
                    remaining[bucket] -= 1
                    return true
                }
            }
        }
        guard items.count == count else { throw Self.invalid }
        self.folders = folders
        self.items = items
        self.destination = destination
    }

    private static var invalid: ArchiveError {
        ArchiveError(message: "Could not verify the bulk transfer plan. Refresh the preview.")
    }

    var total: Int { items.count }
    var account: String { identity.components(separatedBy: field)[2] }
    var backend: ArchiveBackend { mode == "local" ? .local : .structured }
    var modeLabel: String { backend == .local ? "Single folder" : "Preserve folder structure" }

    func batchArguments() throws -> [String] {
        guard pending > 0, pending <= Self.batchSize, position >= 0,
              position <= items.count, pending <= items.count - position else { throw Self.invalid }
        var selectedFolders: [String] = []
        var remap: [Int: Int] = [:]
        var rows: [String] = []
        for item in items[position..<(position + pending)] {
            guard item.folder > 0, item.folder <= folders.count else { throw Self.invalid }
            if remap[item.folder] == nil {
                selectedFolders.append(folders[item.folder - 1])
                remap[item.folder] = selectedFolders.count
            }
            rows.append([String(remap[item.folder]!), item.id, item.sent].joined(separator: field))
        }
        return ["mass-batch", identity, selectedFolders.joined(separator: row), rows.joined(separator: row)]
    }

    /// A stopped batch confirms only a prefix. The next command may have run;
    /// mark that item uncertain and do not send it again.
    mutating func consume(_ output: String) throws -> String? {
        let cells = output.components(separatedBy: field)
        guard cells.count >= 3, let movedHere = Int(cells[1]), let skippedHere = Int(cells[2]),
              movedHere >= 0, skippedHere >= 0, movedHere <= pending, skippedHere <= pending - movedHere else { throw Self.invalid }
        let acknowledged = movedHere + skippedHere
        if cells[0] == "ok", cells.count == 3, acknowledged == pending {
            position += acknowledged
            pending = 0
            moved += movedHere
            skipped += skippedHere
            return nil
        }
        guard ["paused", "retry"].contains(cells[0]), cells.count == 4, acknowledged < pending else { throw Self.invalid }
        let possiblyMoved = cells[0] == "paused" ? 1 : 0
        position += acknowledged + possiblyMoved
        pending = 0
        moved += movedHere
        skipped += skippedHere
        uncertain += possiblyMoved
        return cells[3]
    }

    /// With no reply, after an app/worker crash no item in the last batch can
    /// be presumed safe to repeat. A fresh preview can find those still present.
    mutating func setAsidePending() {
        position += pending
        uncertain += pending
        pending = 0
    }

    private static var path: URL {
        FileManager.default.homeDirectoryForCurrentUser
            .appendingPathComponent("Library/Application Support/Outlook Archive Global/MassTransfer", isDirectory: true)
            .appendingPathComponent("current.json")
    }
    private static var progressPath: URL { path.deletingLastPathComponent().appendingPathComponent("progress.json") }

    private struct Progress: Codable {
        let id: UUID
        let position: Int
        let moved: Int
        let skipped: Int
        let uncertain: Int
        let pending: Int
    }

    private static func prepareDirectory() throws -> URL {
        let directory = path.deletingLastPathComponent()
        let manager = FileManager.default
        try manager.createDirectory(at: directory, withIntermediateDirectories: true, attributes: [.posixPermissions: 0o700])
        try manager.setAttributes([.posixPermissions: 0o700], ofItemAtPath: directory.path)
        return directory
    }

    static func lock() throws -> FileHandle {
        let directory = FileManager.default.homeDirectoryForCurrentUser
            .appendingPathComponent("Library/Application Support/Outlook Archive/MassTransfer", isDirectory: true)
        try FileManager.default.createDirectory(at: directory, withIntermediateDirectories: true,
                                                attributes: [.posixPermissions: 0o700])
        // Both editions control the same Outlook instance.
        let file = directory.appendingPathComponent("operation.lock")
        let fd = open(file.path, O_CREAT | O_RDWR | O_NOFOLLOW | O_CLOEXEC, 0o600)
        guard fd >= 0 else { throw ArchiveError(message: "Could not acquire the bulk transfer lock.") }
        guard flock(fd, LOCK_EX | LOCK_NB) == 0 else {
            close(fd)
            throw ArchiveError(message: "A bulk transfer is running in another instance of the app.")
        }
        return FileHandle(fileDescriptor: fd, closeOnDealloc: true)
    }

    static func load() throws -> MassTransfer? {
        guard FileManager.default.fileExists(atPath: path.path) else { return nil }
        var result = try JSONDecoder().decode(Self.self, from: Data(contentsOf: path))
        if let id = result.runID, FileManager.default.fileExists(atPath: progressPath.path) {
            let saved = try JSONDecoder().decode(Progress.self, from: Data(contentsOf: progressPath))
            guard saved.id == id else { throw invalid }
            (result.position, result.moved, result.skipped, result.uncertain, result.pending) =
                (saved.position, saved.moved, saved.skipped, saved.uncertain, saved.pending)
        }
        guard result.identity.components(separatedBy: field).count == 6,
              result.mode == nil || result.mode == "local" || result.mode == "structured",
              result.total > 0,
              result.position >= 0, result.position <= result.total,
              (0...batchSize).contains(result.pending), result.pending <= result.total - result.position,
              (0...result.position).contains(result.moved),
              (0...result.position).contains(result.skipped),
              result.skipped <= result.position - result.moved,
              result.uncertain == result.position - result.moved - result.skipped,
              result.items.allSatisfy({ $0.folder > 0 && $0.folder <= result.folders.count }) else { throw invalid }
        return result
    }

    mutating func savePlan() throws {
        _ = try Self.prepareDirectory()
        if runID == nil { runID = UUID() }
        // Once the old progress file is removed the new plan is itself a
        // complete checkpoint, so there is no cross-file commit window.
        if FileManager.default.fileExists(atPath: Self.progressPath.path) {
            try FileManager.default.removeItem(at: Self.progressPath)
        }
        try JSONEncoder().encode(self).write(to: Self.path, options: .atomic)
    }

    mutating func saveProgress() throws {
        if runID == nil { try savePlan(); return }
        let progress = Progress(id: runID!, position: position, moved: moved, skipped: skipped,
                                uncertain: uncertain, pending: pending)
        try JSONEncoder().encode(progress).write(to: Self.progressPath, options: .atomic)
    }

    static func discard() throws {
        if FileManager.default.fileExists(atPath: path.path) {
            try FileManager.default.removeItem(at: path)
        }
        if FileManager.default.fileExists(atPath: progressPath.path) {
            try FileManager.default.removeItem(at: progressPath)
        }
    }
}

@MainActor
final class MassTransferController: ObservableObject {
    @Published var plan: MassTransfer?
    @Published var busy = false
    @Published var pausing = false
    @Published var status: String?
    @Published var error: String?
    @Published var checkpointUnreadable = false
    @Published var confirmResume = false
    @Published var confirmDiscard = false

    func refresh() {
        do {
            plan = try MassTransfer.load()
            checkpointUnreadable = false
        } catch {
            checkpointUnreadable = true
            self.error = "Could not read the saved plan: \(error.localizedDescription)"
        }
    }

    func start(using backend: ArchiveBackend, snapshot: TransferSnapshot, previewCount: Int,
               limit: SnapshotLimit, count: Int, destination: String) async {
        guard count <= MassTransfer.maxMessages else {
            error = "A plan supports up to 100,000 messages. Lower the limit or choose a narrower date range."
            return
        }
        await run {
            guard try MassTransfer.load() == nil else {
                throw ArchiveError(message: "A saved transfer already exists. Resume it or remove the plan.")
            }
            var plan = try MassTransfer(manifest: snapshot.manifest, count: count,
                                        destination: destination, backend: backend, previewCount: previewCount, limit: limit)
            try plan.savePlan()
            return plan
        }
    }

    func resume() async {
        await run {
            guard var plan = try MassTransfer.load() else { return nil }
            if plan.pending > 0 {
                plan.setAsidePending()
                try plan.saveProgress()
            }
            return plan
        }
    }

    private func run(_ prepare: () async throws -> MassTransfer?) async {
        guard !busy else { return }
        busy = true
        pausing = false
        status = "Checking bulk transfer plan…"
        error = nil
        defer { busy = false }
        do {
            let lock = try MassTransfer.lock()
            defer { try? lock.close() }
            guard var current = try await prepare() else { plan = nil; status = nil; return }
            plan = current
            status = "Outlook is moving messages in batches…"
            while current.position < current.total && !pausing {
                current.pending = min(MassTransfer.batchSize, current.total - current.position)
                let arguments = try current.batchArguments()
                try current.saveProgress()
                plan = current
                let reply = try await Backend.run(arguments, using: current.backend)
                let failure = try current.consume(reply)
                try current.saveProgress()
                plan = current
                if let failure {
                    status = "Plan saved."
                    error = "\(failure) Check Outlook before continuing."
                    return
                }
            }
            if current.position == current.total {
                try MassTransfer.discard()
                plan = nil
                status = "Plan complete. Outlook confirmed: \(current.moved.formatted()). Skipped: \(current.skipped.formatted()). Unconfirmed: \(current.uncertain.formatted()). Check the local archive."
            } else {
                status = "Transfer paused after the batch. Plan saved."
            }
        } catch {
            refresh()
            self.error = error.localizedDescription
            status = plan == nil ? nil : "Plan saved. Check Outlook before continuing."
        }
    }

    func discard() {
        guard !busy else { return }
        do {
            let lock = try MassTransfer.lock()
            defer { try? lock.close() }
            try MassTransfer.discard()
            plan = nil
            checkpointUnreadable = false
            status = nil
            error = nil
        } catch { self.error = error.localizedDescription }
    }
}

struct MassTransferPanel: View {
    @ObservedObject var controller: MassTransferController
    let resume: () -> Void

    var body: some View {
        if controller.plan != nil || controller.status != nil || controller.error != nil {
            GroupBox("Bulk transfer") {
                VStack(alignment: .leading, spacing: 8) {
                    if let plan = controller.plan {
                        Text("\(plan.modeLabel) · \(plan.account)").font(.headline)
                        Text(plan.destination).foregroundStyle(.secondary)
                        ProgressView(value: Double(plan.position), total: Double(plan.total)) {
                            Text("Processed \(plan.position.formatted()) of \(plan.total.formatted())")
                        }
                        Text("Outlook confirmed: \(plan.moved.formatted()) · Skipped: \(plan.skipped.formatted()) · Unconfirmed: \((plan.uncertain + (!controller.busy ? plan.pending : 0)).formatted())")
                            .font(.caption)
                    }
                    if let status = controller.status { Text(status) }
                    if let error = controller.error {
                        Label(error, systemImage: "exclamationmark.triangle").foregroundStyle(.red).textSelection(.enabled)
                    }
                    HStack {
                        if controller.busy, controller.plan != nil {
                            Button(controller.pausing ? "Pausing after this batch…" : "Pause after batch") { controller.pausing = true }
                                .disabled(controller.pausing)
                        } else if !controller.busy {
                            if controller.plan != nil && !controller.checkpointUnreadable {
                                Button("Resume…") { controller.confirmResume = true }
                            }
                            if controller.plan != nil || controller.checkpointUnreadable {
                                Button("Remove plan…") { controller.confirmDiscard = true }
                            }
                        }
                    }
                }.padding(7)
            }
            .alert("Resume saved transfer?", isPresented: $controller.confirmResume) {
                Button("Cancel", role: .cancel) {}
                Button("Resume", action: resume)
            } message: {
                Text("Wait for Outlook to finish and check the source and local folders. Unconfirmed messages are not retried automatically; a new preview can find them.")
            }
            .alert("Remove saved plan?", isPresented: $controller.confirmDiscard) {
                Button("Back", role: .cancel) {}
                Button("Remove plan", role: .destructive) { controller.discard() }
            } message: {
                Text("Messages already moved will not return to their source folders.")
            }
        }
    }
}
