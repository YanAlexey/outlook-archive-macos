import AppKit
import SwiftUI

#if !UNIFIED_ARCHIVE
@main
struct StructuredArchiveApp: App {
    @StateObject private var state = BranchArchiveState()

    var body: some Scene {
        Window("Outlook Structured Archive", id: "structured-archive") {
            StructuredArchiveWindow(state: state)
        }
        .defaultSize(width: 680, height: 710)
    }
}
#endif

struct BranchPreview {
    let token: String
    let account: String
    let source: String
    let destination: String
    let cutoff: String
    let matched: Int
    let matchedFolders: Int
    let batch: Int
    let batchFolders: Int
    let matchesPerBranch: [Int]

    init(_ output: String) throws {
        let fields = output.split(separator: "\u{1F}", omittingEmptySubsequences: false)
        guard fields.count == 10, !fields[0].isEmpty,
              let matched = Int(fields[5]), let matchedFolders = Int(fields[6]),
              let batch = Int(fields[7]), let batchFolders = Int(fields[8]),
              batch >= 0, matched >= batch,
              batchFolders >= 0, batchFolders <= batch, matchedFolders >= batchFolders else {
            throw ArchiveError(message: "Could not read the Outlook preview.")
        }
        token = String(fields[0])
        account = String(fields[1])
        source = String(fields[2])
        destination = String(fields[3])
        cutoff = String(fields[4])
        self.matched = matched
        self.matchedFolders = matchedFolders
        self.batch = batch
        self.batchFolders = batchFolders
        let counts = fields[9].split(separator: ",", omittingEmptySubsequences: false)
        let parsed = counts.compactMap { Int($0) }
        guard !parsed.isEmpty, parsed.count == counts.count, parsed.allSatisfy({ (0...batch).contains($0) }),
              parsed.reduce(Int64(0), { $0 + Int64($1) }) == Int64(batch) else {
            throw ArchiveError(message: "Could not read the message counts by folder.")
        }
        matchesPerBranch = parsed
    }
}

@MainActor
final class BranchArchiveState: ObservableObject {
    @Published var sources: [LocalFolder] = []
    @Published var dateFilter = ArchiveDateFilter()
    @Published var transferLimit = TransferLimit()
    @Published var separateLimits = false
    @Published var branchLimits: [String: String] = [:]
    @Published var inboxCount: Int?
    @Published var picking = false
    @Published var confirming = false
    @Published var activity: String?
    @Published var preview: BranchPreview?
    var snapshot: TransferSnapshot?
    @Published var result: String?
    @Published var error: String?
    @Published var reader: BatchReaderRequest?
}

struct StructuredArchiveWindow: View {
    @ObservedObject var state: BranchArchiveState
    @StateObject private var mass = MassTransferController()
    var onMove: () -> Void = {}
    private var branches: [(id: String, title: String)] {
        state.sources.isEmpty ? [("", "Inbox")] : state.sources.map { ($0.id, $0.path) }
    }

    private var folderQuotas: [String]? {
        var quotas: [String] = []
        for branch in branches {
            var entry = TransferLimit()
            entry.text = (state.branchLimits[branch.id] ?? "").trimmingCharacters(in: .whitespaces)
            if entry.text.isEmpty { quotas.append("all") }
            else if let number = entry.number { quotas.append(String(number)) }
            else { return nil }
        }
        return quotas
    }

    private var perBranchPlanned: [Int]? {
        guard let preview = state.preview, let quotas = folderQuotas,
              quotas.count == preview.matchesPerBranch.count else { return nil }
        return zip(quotas, preview.matchesPerBranch).map { min(Int($0.0) ?? $0.1, $0.1) }
    }

    private var plannedCount: Int {
        state.separateLimits ? perBranchPlanned?.reduce(0, +) ?? 0 :
            state.transferLimit.moveCount(matching: state.preview?.batch ?? 0)
    }

    private var arguments: [String]? {
        guard let dateArgument = state.dateFilter.argument else { return nil }
        return [dateArgument, "all", state.sources.map(\.id).joined(separator: ",")]
    }

    var body: some View {
        VStack(spacing: 0) {
            ScrollView {
                VStack(alignment: .leading, spacing: 18) {
                    HStack(spacing: 14) {
                        Image(systemName: "folder.badge.gearshape")
                            .font(.system(size: 24, weight: .semibold))
                            .foregroundStyle(archiveAccent)
                            .frame(width: 54, height: 54)
                            .background(archiveAccent.opacity(0.12), in: RoundedRectangle(cornerRadius: 14))
                            .accessibilityHidden(true)
                        VStack(alignment: .leading, spacing: 4) {
                            Text("Archive with folder structure").font(.title.bold())
                            Text("Classic Outlook · Exchange → On My Computer")
                                .foregroundStyle(.secondary)
                        }
                    }
                    settings
                    MassTransferPanel(controller: mass, resume: resumeMass)
                    previewPanel
                    Label("Messages are moved, not copied. After sync they will no longer appear in their source folders on the web. The local archive is not synced.",
                          systemImage: "info.circle")
                        .font(.callout)
                        .foregroundStyle(.secondary)
                        .fixedSize(horizontal: false, vertical: true)
                }
                .padding(24)
                .frame(maxWidth: .infinity, alignment: .leading)
            }
            Divider()
            HStack {
                Spacer()
                Button("Preview") { runPreview() }
                    .keyboardShortcut(.defaultAction)
                    .disabled(arguments == nil || state.activity != nil)
                Button(plannedCount == 0 ? "Move…" : "Move (\(plannedCount.formatted()))…") { state.confirming = true }
                    .buttonStyle(.borderedProminent)
                    .disabled(plannedCount == 0 || state.activity != nil || mass.plan != nil || mass.checkpointUnreadable)
            }
            .controlSize(.large)
            .padding(.horizontal, 24)
            .padding(.vertical, 15)
        }
        .frame(minWidth: 590, minHeight: 550)
        .onChange(of: state.dateFilter) { resetPreview() }
        .task {
            mass.refresh()
            if let result = try? await Backend.run(["inbox-count"], using: .structured), !Task.isCancelled {
                state.inboxCount = Int(result)
            }
        }
        .sheet(item: $state.reader) { BatchReader(request: $0) }
        .sheet(isPresented: $state.picking) {
            FolderPicker(initialSelection: nil,
                         title: "Exchange mailbox folders",
                         help: "Select one or more folders. Counts exclude subfolders, but the transfer includes them automatically.",
                         emptyMessage: "Outlook returned no eligible Exchange folders.",
                         loadCommand: "folders",
                         backend: .structured,
                         initialChecked: Set(state.sources.map(\.id)),
                         onSelectMany: { folders in
                             state.sources = folders
                             resetPreview()
                         },
                         openOutlook: openOutlook)
        }
        .alert("Move messages while preserving folder structure?", isPresented: $state.confirming) {
            Button("Cancel", role: .cancel) {}
            Button("Move", role: .destructive) { runMove() }
        } message: {
            if let preview = state.preview {
                Text("Messages to move: up to \(plannedCount.formatted())\n\(preview.destination)\nMissing local folders will be created. Messages will leave their source folders in Exchange.")
            }
        }
    }

    private var settings: some View {
        GroupBox {
            VStack(alignment: .leading, spacing: 12) {
                HStack(spacing: 12) {
                    VStack(alignment: .leading, spacing: 4) {
                        Text("Source Exchange folders")
                        Text(state.sources.isEmpty
                             ? "Inbox · messages: \(state.inboxCount?.formatted() ?? "—")"
                             : state.sources.map(\.displayName).joined(separator: "\n"))
                            .foregroundStyle(.secondary)
                            .fixedSize(horizontal: false, vertical: true)
                        Text("Subfolders included").font(.caption).foregroundStyle(.secondary)
                    }
                    Spacer()
                    Button("Choose folders…") { state.picking = true }
                    if !state.sources.isEmpty {
                        Button("Reset") {
                            state.sources = []
                            resetPreview()
                        }
                    }
                }
                Divider()
                ArchiveDateFilterControls(filter: $state.dateFilter, accent: archiveAccent)
                Divider()
                Toggle("Set a limit for each folder", isOn: $state.separateLimits)
                    .toggleStyle(.checkbox)
                if state.separateLimits {
                    ForEach(branches, id: \.id) { branch in
                        HStack {
                            Text(branch.title).fixedSize(horizontal: false, vertical: true)
                            Spacer()
                            TextField("Unlimited", text: Binding(
                                get: { state.branchLimits[branch.id] ?? "" },
                                set: { state.branchLimits[branch.id] = $0 }
                            ))
                            .multilineTextAlignment(.trailing)
                            .frame(width: 100)
                            .accessibilityLabel("Limit: \(branch.title)")
                        }
                    }
                    Text("Leave blank for no limit. A separately selected subfolder does not count against its parent. Preview is not limited.")
                        .font(.caption).foregroundStyle(.secondary)
                    if folderQuotas == nil {
                        Text("Enter a positive whole number or leave this blank.")
                            .font(.caption).foregroundStyle(.red)
                    }
                } else {
                    TransferLimitControls(limit: $state.transferLimit)
                }
                Text("The previewed transfer runs in batches of up to 50 messages. Progress is saved after each batch.")
                    .font(.caption).foregroundStyle(.secondary)
            }
            .padding(7)
        } label: {
            Label("Settings", systemImage: "slider.horizontal.3").font(.headline)
        }
        .disabled(state.activity != nil)
    }

    private var archiveAccent: Color {
        #if UNIFIED_ARCHIVE
        ArchiveBrand.accent
        #else
        Color.accentColor
        #endif
    }

    private var previewPanel: some View {
        GroupBox {
            VStack(alignment: .leading, spacing: 8) {
                if let activity = state.activity {
                    ProgressView(activity).controlSize(.small)
                } else if let error = state.error {
                    Label(error, systemImage: "exclamationmark.triangle").foregroundStyle(.red).textSelection(.enabled)
                } else if let result = state.result {
                    Label(result, systemImage: "checkmark.circle").textSelection(.enabled)
                    Button("Open Outlook", action: openOutlook)
                } else if let preview = state.preview {
                    Text(preview.account).font(.headline)
                    Text(preview.source).textSelection(.enabled)
                    Text(preview.destination).textSelection(.enabled)
                    Text("Cutoff date: \(state.dateFilter.previewLabel(exclusiveCutoff: preview.cutoff))")
                        .foregroundStyle(.secondary)
                    Divider()
                    LabeledContent("Matches date filter", value: "\(preview.matched.formatted()) · folders: \(preview.matchedFolders.formatted())")
                    if state.separateLimits, let counts = perBranchPlanned {
                        ForEach(Array(zip(branches, counts)), id: \.0.id) { entry in
                            LabeledContent(entry.0.title, value: "\(entry.1.formatted()) to move")
                        }
                        LabeledContent("Total to move", value: plannedCount.formatted())
                    } else if !state.separateLimits && state.transferLimit.enabled && state.transferLimit.number != nil {
                        LabeledContent("Maximum to move", value: plannedCount.formatted())
                    }
                    if preview.batch > 0 {
                        Button("View messages…", systemImage: "envelope") {
                            guard let arguments else { return }
                            state.reader = BatchReaderRequest(backend: .structured, arguments: arguments + [preview.token], count: preview.batch)
                        }
                    }
                } else {
                    Text("Preview counts matching messages in selected folders and their subfolders. It does not create folders or change mail.")
                        .foregroundStyle(.secondary)
                }
            }
            .frame(maxWidth: .infinity, alignment: .leading)
            .padding(7)
        } label: {
            Label(state.result == nil ? "Preview" : "Result", systemImage: "tray").font(.headline)
        }
    }

    private func resetPreview() {
        state.preview = nil
        state.snapshot = nil
        state.result = nil
        state.error = nil
    }

    private func runPreview() {
        guard let arguments, state.activity == nil else { return }
        resetPreview()
        state.activity = "Checking Exchange folders and messages…"
        Task {
            defer { state.activity = nil }
            do {
                let snapshot = try await TransferSnapshot(Backend.run(["snapshot-preview"] + arguments, using: .structured))
                let preview = try BranchPreview(snapshot.summary)
                guard preview.matchesPerBranch.count == branches.count else {
                    throw ArchiveError(message: "The selected folders changed. Select them again.")
                }
                state.snapshot = snapshot
                state.preview = preview
            } catch {
                state.error = error.localizedDescription
            }
        }
    }

    private func runMove() {
        guard let snapshot = state.snapshot, let preview = state.preview, plannedCount > 0,
              state.activity == nil, mass.plan == nil, !mass.checkpointUnreadable else { return }
        let limit: SnapshotLimit
        if state.separateLimits {
            guard let quotas = folderQuotas else { return }
            limit = .branches(routes: state.sources.map(\.id), quotas: quotas)
        } else {
            limit = .total
        }
        startMass(snapshot: snapshot, preview: preview, limit: limit, count: plannedCount)
    }

    private func startMass(snapshot: TransferSnapshot, preview: BranchPreview, limit: SnapshotLimit, count: Int) {
        onMove()
        resetPreview()
        state.activity = "Preparing bulk transfer…"
        Task {
            defer { state.activity = nil }
            await mass.start(using: .structured, snapshot: snapshot, previewCount: preview.batch,
                             limit: limit, count: count, destination: preview.destination)
        }
    }

    private func resumeMass() {
        guard state.activity == nil else { return }
        onMove()
        resetPreview()
        state.activity = "Resuming bulk transfer…"
        Task {
            defer { state.activity = nil }
            await mass.resume()
        }
    }

    private func openOutlook() {
        guard let url = NSWorkspace.shared.urlForApplication(withBundleIdentifier: "com.microsoft.Outlook") else { return }
        NSWorkspace.shared.openApplication(at: url, configuration: .init())
    }
}
