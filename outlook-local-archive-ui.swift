import AppKit
import SwiftUI

#if !STRUCTURED_ARCHIVE && !UNIFIED_ARCHIVE
@main
struct LocalArchiveApp: App {
    @StateObject private var state = ArchiveState()

    var body: some Scene {
        Window("Outlook Local Archive", id: "archive") {
            ArchiveWindow(state: state)
        }
        .defaultSize(width: 650, height: 720)
    }
}
#endif

#if !STRUCTURED_ARCHIVE
struct Preview {
    let token: String
    let account: String
    let cutoff: String
    let count: Int
    let destination: String

    init(_ output: String) throws {
        let fields = output.split(separator: "\u{1F}", omittingEmptySubsequences: false)
        guard fields.count == 5, !fields[0].isEmpty, let count = Int(fields[3]), count >= 0, !fields[4].isEmpty else {
            throw ArchiveError(message: "Could not read the Outlook response. Refresh the preview.")
        }
        token = String(fields[0])
        account = String(fields[1])
        cutoff = String(fields[2])
        self.count = count
        destination = String(fields[4])
    }
}
#endif

struct LocalFolder: Identifiable {
    let id: String
    let path: String
    let count: Int

    var displayName: String { "\(path) · messages: \(count.formatted())" }

    static func parse(_ output: String) throws -> [Self] {
        var seen = Set<String>()
        return try output.split(separator: "\u{1E}").map { row in
            let fields = row.split(separator: "\u{1F}", omittingEmptySubsequences: false)
            guard fields.count == 3, !fields[0].isEmpty, !fields[1].isEmpty,
                  let count = Int(fields[2]), count >= 0,
                  seen.insert(String(fields[0])).inserted else {
                throw ArchiveError(message: "Could not read the Outlook local folder list.")
            }
            return Self(id: String(fields[0]), path: String(fields[1]), count: count)
        }
    }
}

struct ArchiveError: LocalizedError {
    let message: String
    var errorDescription: String? { message }
}

enum ArchiveBackend: String {
    case local = "outlook-local-archive"
    case structured = "outlook-structured-archive"
}

enum Backend {
    static func run(_ arguments: [String], using backend: ArchiveBackend = .local) async throws -> String {
        guard let resource = Bundle.main.url(forResource: backend.rawValue, withExtension: "scpt") else {
            throw ArchiveError(message: "The archive script is missing from the application.")
        }
        return try await runProcess(URL(fileURLWithPath: "/usr/bin/osascript"), arguments: [resource.path] + arguments)
    }

    static func runProcess(_ executable: URL, arguments: [String]) async throws -> String {
        return try await Task.detached(priority: .userInitiated) {
            let process = Process()
            let output = Pipe()
            process.executableURL = executable
            process.arguments = arguments
            process.standardInput = FileHandle.nullDevice
            process.standardOutput = output
            process.standardError = output
            try process.run()
            let data = output.fileHandleForReading.readDataToEndOfFile()
            process.waitUntilExit()
            let text = String(decoding: data, as: UTF8.self).trimmingCharacters(in: .newlines)
            guard process.terminationStatus == 0 else {
                if text.contains("-1743") || text.contains("Not authorized to send Apple events") {
                    throw ArchiveError(message: "Allow the app to control Microsoft Outlook in System Settings → Privacy & Security → Automation.")
                }
                let detail = text
                    .replacingOccurrences(of: #"^[^\n]*?\.scpt:\s*(?:\d+:\d+:\s*)?(?:execution error:\s*)?"#, with: "", options: .regularExpression)
                    .replacingOccurrences(of: #"^execution error:\s*"#, with: "", options: .regularExpression)
                    .replacingOccurrences(of: #" \(-?\d+\)$"#, with: "", options: .regularExpression)
                throw ArchiveError(message: detail.isEmpty ? "Outlook did not respond. Check that classic Outlook is open." : detail)
            }
            return text
        }.value
    }
}

struct BatchReaderRequest: Identifiable {
    let id = UUID()
    let backend: ArchiveBackend
    let arguments: [String]
    let count: Int

    var listCommand: String { backend == .local ? "gui-list" : "list-mail" }
    var readCommand: String { backend == .local ? "gui-read" : "read-mail" }
}

struct ArchiveDateFilter: Equatable {
    enum Mode: Hashable { case days, date }
    static let monthPresets = [12, 9, 6, 3, 2, 1]
    static let defaultDays = days(inMonths: 12)
    var mode: Mode = .days
    var days = String(ArchiveDateFilter.defaultDays)
    var date = Calendar.current.date(byAdding: .day, value: -365, to: Date()) ?? Date()
    var includesSelectedDay = false

    var dayCount: Int? {
        let input = days.trimmingCharacters(in: .whitespaces)
        guard input.utf8.allSatisfy({ (48...57).contains($0) }),
              let value = Int(input), (1...36500).contains(value) else { return nil }
        return value
    }

    var dayCutoff: Date? {
        guard let dayCount else { return nil }
        let calendar = Calendar.current
        return calendar.date(byAdding: .day, value: -dayCount, to: calendar.startOfDay(for: Date()))
    }

    /// Month presets fill the day field with the exact calendar distance, so month lengths stay correct.
    static func days(inMonths months: Int) -> Int {
        let calendar = Calendar.current
        let today = calendar.startOfDay(for: Date())
        guard let past = calendar.date(byAdding: .month, value: -months, to: today),
              let distance = calendar.dateComponents([.day], from: past, to: today).day else {
            return months * 30
        }
        return max(1, distance)
    }

    var argument: String? {
        if mode == .days {
            guard let dayCount else { return nil }
            return String(dayCount)
        }
        let formatter = DateFormatter()
        formatter.locale = Locale(identifier: "en_US_POSIX")
        formatter.calendar = Calendar(identifier: .gregorian)
        formatter.timeZone = .current
        formatter.dateFormat = "yyyy-MM-dd"
        return (includesSelectedDay ? "through:" : "date:") + formatter.string(from: date)
    }

    func previewLabel(exclusiveCutoff: String) -> String {
        if mode == .date && includesSelectedDay {
            return date.formatted(date: .long, time: .omitted) + " inclusive"
        }
        return exclusiveCutoff + " (exclusive)"
    }

    static func monthsWord(_ count: Int) -> String {
        count == 1 ? "month" : "months"
    }
}

struct ArchiveDateFilterControls: View {
    @Binding var filter: ArchiveDateFilter
    let accent: Color

    var body: some View {
        VStack(alignment: .leading, spacing: 10) {
            Picker("Filter messages", selection: $filter.mode) {
                Text("By age").tag(ArchiveDateFilter.Mode.days)
                Text("By date").tag(ArchiveDateFilter.Mode.date)
            }
            .pickerStyle(.segmented)
            if filter.mode == .days {
                HStack {
                    Text("Messages older than")
                    Spacer()
                    TextField("Age in days", text: $filter.days)
                        .multilineTextAlignment(.trailing)
                        .frame(width: 76)
                        .accessibilityLabel("Age in days")
                    Text("days").foregroundStyle(.secondary)
                }
                HStack(spacing: 8) {
                    ForEach(ArchiveDateFilter.monthPresets, id: \.self) { months in
                        let days = ArchiveDateFilter.days(inMonths: months)
                        Button("\(months) \(ArchiveDateFilter.monthsWord(months))") { filter.days = String(days) }
                            .tint(filter.days == String(days) ? accent : nil)
                            .help("\(days) days")
                    }
                }
                if let cutoff = filter.dayCutoff {
                    Text("Includes mail before \(cutoff.formatted(date: .long, time: .omitted)), excluding that date.")
                        .font(.caption).foregroundStyle(.secondary)
                } else {
                    Text("Enter a whole number from 1 to 36,500.").foregroundStyle(.red).font(.caption)
                }
            } else {
                HStack {
                    DatePicker("Move mail before", selection: $filter.date,
                               in: ...Date(), displayedComponents: .date)
                    Button("Today") {
                        filter.date = Date()
                        filter.includesSelectedDay = true
                    }
                }
                Toggle("Include selected date", isOn: $filter.includesSelectedDay)
                if filter.includesSelectedDay {
                    Text("Includes the entire selected day in local time.")
                        .font(.caption).foregroundStyle(.secondary)
                }
            }
        }
    }
}

struct TransferLimit {
    var enabled = false
    var text = "100"

    var number: Int? {
        let input = text.trimmingCharacters(in: .whitespaces)
        guard input.utf8.allSatisfy({ (48...57).contains($0) }),
              let number = Int(input), (1...Int(Int32.max)).contains(number) else { return nil }
        return number
    }

    func moveCount(matching: Int) -> Int {
        enabled ? min(matching, number ?? 0) : matching
    }
}

struct TransferLimitControls: View {
    @Binding var limit: TransferLimit

    var body: some View {
        VStack(alignment: .leading, spacing: 6) {
            HStack {
                Toggle("Limit the number of messages to move", isOn: $limit.enabled)
                    .toggleStyle(.checkbox)
                if limit.enabled {
                    Spacer()
                    TextField("Maximum messages", text: $limit.text)
                        .multilineTextAlignment(.trailing)
                        .frame(width: 100)
                }
            }
            if limit.enabled {
                if limit.number == nil {
                    Text("Enter a positive whole number.").font(.caption).foregroundStyle(.red)
                } else {
                    Text("Oldest messages move first. Preview shows all matches.")
                        .font(.caption).foregroundStyle(.secondary)
                }
            }
        }
    }
}

private struct BatchMail: Identifiable {
    let id: Int
    let subject: String
    let sender: String
    let date: String
    let folder: String

    static func parse(_ output: String, count: Int) throws -> [Self] {
        let rows = output.split(separator: "\u{1E}")
        guard rows.count == count else {
            throw ArchiveError(message: "The batch changed. Refresh the preview.")
        }
        return try rows.enumerated().map { offset, row in
            let fields = row.split(separator: "\u{1F}", omittingEmptySubsequences: false)
            guard fields.count == 4 else {
                throw ArchiveError(message: "Could not read the Outlook message list.")
            }
            return Self(id: offset + 1, subject: fields[0].isEmpty ? "No subject" : String(fields[0]),
                        sender: String(fields[1]), date: String(fields[2]), folder: String(fields[3]))
        }
    }
}

@MainActor
private final class BatchReaderState: ObservableObject {
    @Published var messages: [BatchMail] = []
    @Published var selection: Int?
    @Published var listError: String?
    @Published var content: (index: Int, result: Result<String, Error>)?
}

struct BatchReader: View {
    @Environment(\.dismiss) private var dismiss
    @StateObject private var state = BatchReaderState()
    let request: BatchReaderRequest

    var body: some View {
        VStack(alignment: .leading, spacing: 12) {
            HStack {
                Label("Messages in batch: \(request.count)", systemImage: "envelope").font(.headline)
                Spacer()
                Button("Close") { dismiss() }.keyboardShortcut(.cancelAction)
            }
            Text("Oldest first. Message bodies are shown as plain text, without HTML or attachments.")
                .font(.callout).foregroundStyle(.secondary)
            if let error = state.listError {
                Label(error, systemImage: "exclamationmark.triangle").foregroundStyle(.red)
            } else if state.messages.isEmpty {
                ProgressView("Loading messages…").controlSize(.small)
            } else {
                HSplitView {
                    List(state.messages, selection: $state.selection) { mail in
                        VStack(alignment: .leading, spacing: 4) {
                            Text(mail.subject).fontWeight(.semibold).lineLimit(2)
                            if !mail.sender.isEmpty { Text(mail.sender).lineLimit(1) }
                            Text(mail.folder + " · " + mail.date).lineLimit(2)
                        }
                        .font(.callout)
                        .padding(.vertical, 3)
                        .tag(mail.id)
                    }
                    .listStyle(.bordered)
                    .frame(minWidth: 225, idealWidth: 260)
                    .accessibilityLabel("Messages in batch")

                    if let mail = state.messages.first(where: { $0.id == state.selection }) {
                        ScrollView {
                            VStack(alignment: .leading, spacing: 8) {
                                Text(mail.subject).font(.headline)
                                if !mail.sender.isEmpty { Text("From: \(mail.sender)") }
                                Text(mail.date + " · " + mail.folder).font(.callout).foregroundStyle(.secondary)
                                Divider()
                                if let content = state.content, content.index == mail.id {
                                    switch content.result {
                                    case let .failure(error):
                                        Label(error.localizedDescription, systemImage: "exclamationmark.triangle").foregroundStyle(.red)
                                    case let .success(reading):
                                        Text(verbatim: reading.isEmpty ? "The message body is unavailable." : reading)
                                            .textSelection(.enabled)
                                    }
                                } else {
                                    ProgressView("Reading message…").controlSize(.small)
                                }
                            }
                            .frame(maxWidth: .infinity, alignment: .leading)
                            .padding(14)
                        }
                        .frame(minWidth: 300)
                    } else {
                        Text("Select a message from the list.").foregroundStyle(.secondary)
                            .frame(minWidth: 300, maxWidth: .infinity, maxHeight: .infinity)
                    }
                }
            }
        }
        .padding(20)
        .frame(width: 690, height: 490, alignment: .topLeading)
        .task {
            do {
                let response = try await Backend.run([request.listCommand] + request.arguments, using: request.backend)
                guard !Task.isCancelled else { return }
                state.messages = try BatchMail.parse(response, count: request.count)
            } catch {
                if !Task.isCancelled { state.listError = error.localizedDescription }
            }
        }
        .task(id: state.selection) {
            guard let index = state.selection else { return }
            state.content = nil
            do {
                let result = try await Backend.run([request.readCommand] + request.arguments + [String(index)], using: request.backend)
                if !Task.isCancelled && state.selection == index { state.content = (index, .success(result)) }
            } catch {
                if !Task.isCancelled && state.selection == index { state.content = (index, .failure(error)) }
            }
        }
    }

}

#if !STRUCTURED_ARCHIVE
@MainActor
final class ArchiveState: ObservableObject {
    @Published var dateFilter = ArchiveDateFilter()
    @Published var transferLimit = TransferLimit()
    @Published var inboxCount: Int?
    @Published var preview: Preview?
    var snapshot: TransferSnapshot?
    @Published var result: String?
    @Published var error: String?
    @Published var activity: String?
    @Published var confirming = false
    @Published var pickingFolder = false
    @Published var destination: LocalFolder?
    @Published var reader: BatchReaderRequest?
}

struct ArchiveWindow: View {
    @ObservedObject var state: ArchiveState
    @StateObject private var mass = MassTransferController()
    var onMove: () -> Void = {}

    private var archiveAccent: Color {
        #if UNIFIED_ARCHIVE
        ArchiveBrand.accent
        #else
        Color.accentColor
        #endif
    }

    private var dateArgument: String? { state.dateFilter.argument }
    private var matchingCount: Int { state.preview?.count ?? 0 }
    private var plannedCount: Int { state.transferLimit.moveCount(matching: matchingCount) }
    private var destinationPath: String {
        state.preview?.destination ?? state.destination?.path ?? "On My Computer → Local Archive"
    }

    var body: some View {
        VStack(alignment: .leading, spacing: 0) {
            ScrollView {
                VStack(alignment: .leading, spacing: 18) {
                    header
                    settings
                    MassTransferPanel(controller: mass, resume: resumeMass)
                    previewPanel
                    Label("Moved Exchange messages will disappear from Inbox on the web. The local archive is available only on this Mac.",
                          systemImage: "info.circle")
                        .font(.callout)
                        .foregroundStyle(.secondary)
                        .fixedSize(horizontal: false, vertical: true)
                }
                .padding(24)
                .frame(maxWidth: .infinity, alignment: .leading)
            }
            Divider()
            footer
        }
        .frame(minWidth: 580, minHeight: 530)
        .task {
            mass.refresh()
            await refreshInboxCount()
        }
        .onChange(of: state.dateFilter) { resetPreview() }
        .sheet(item: $state.reader) { BatchReader(request: $0) }
        .sheet(isPresented: $state.pickingFolder) {
            FolderPicker(initialSelection: state.destination?.id, openOutlook: openOutlook) { folder in
                state.destination = folder
                resetPreview()
            }
        }
        .alert("Move messages to the local archive?", isPresented: $state.confirming) {
            Button("Cancel", role: .cancel) {}
            Button("Move", role: .destructive) { startMove() }
        } message: {
            Text("Destination: \(destinationPath)\nAccount: \(state.preview?.account ?? "") · Messages: \(plannedCount)\nAfter sync, messages will disappear from Exchange Inbox, including on the web.")
        }
    }

    private var header: some View {
        HStack(spacing: 14) {
            Image(systemName: "archivebox.fill")
                .font(.system(size: 24, weight: .semibold))
                .foregroundStyle(archiveAccent)
                .frame(width: 54, height: 54)
                .background(archiveAccent.opacity(0.12), in: RoundedRectangle(cornerRadius: 14))
                .accessibilityHidden(true)
            VStack(alignment: .leading, spacing: 4) {
                Text("Local Archive").font(.title.bold())
                Text("Classic Outlook · Inbox → On My Computer")
                    .foregroundStyle(.secondary)
            }
        }
        .accessibilityElement(children: .combine)
    }

    private var settings: some View {
        GroupBox {
            VStack(alignment: .leading, spacing: 12) {
                ArchiveDateFilterControls(filter: $state.dateFilter, accent: archiveAccent)
                Divider()
                TransferLimitControls(limit: $state.transferLimit)
                Text("The previewed transfer runs in batches of up to 50 messages. Progress is saved after each batch.")
                    .font(.caption).foregroundStyle(.secondary)
                Divider()
                LabeledContent("Messages in Inbox", value: state.inboxCount?.formatted() ?? "—")
                Divider()
                HStack(alignment: .center, spacing: 12) {
                    VStack(alignment: .leading, spacing: 4) {
                        Text("Destination folder")
                        Text(destinationPath)
                            .font(.callout)
                            .foregroundStyle(.secondary)
                            .fixedSize(horizontal: false, vertical: true)
                        if let folder = state.destination {
                            Text("In folder when selected: \(folder.count.formatted())")
                                .font(.caption).foregroundStyle(.secondary)
                        }
                    }
                    Spacer()
                    Button("Choose folder…") { state.pickingFolder = true }
                }
            }
            .padding(7)
        } label: {
            Label("Settings", systemImage: "slider.horizontal.3").font(.headline)
        }
        .disabled(state.activity != nil)
    }

    private var previewPanel: some View {
        GroupBox {
            VStack(alignment: .leading, spacing: 9) {
                if let activity = state.activity {
                    ProgressView(activity).controlSize(.small)
                } else if let error = state.error {
                    Label(error, systemImage: "exclamationmark.triangle")
                        .foregroundStyle(.red)
                        .textSelection(.enabled)
                    if error.contains("On My Computer") {
                        Button("Open Outlook") { openOutlook() }
                    }
                } else if let result = state.result {
                    Label(result, systemImage: "checkmark.circle")
                        .textSelection(.enabled)
                    Button("Open Outlook") { openOutlook() }
                } else if let preview = state.preview {
                    detail("Source", "Inbox · \(preview.account)")
                    detail("Received before", state.dateFilter.previewLabel(exclusiveCutoff: preview.cutoff))
                    detail("Destination", preview.destination)
                    Divider()
                    detail("Matches date filter", preview.count.formatted())
                    if state.transferLimit.enabled && state.transferLimit.number != nil {
                        detail("Maximum to move", plannedCount.formatted())
                    }
                    if matchingCount > 0 {
                        Button("View messages…", systemImage: "envelope") {
                            guard let dateArgument else { return }
                            let args = [dateArgument, String(matchingCount), preview.token, state.destination?.id ?? ""]
                            state.reader = BatchReaderRequest(backend: .local, arguments: args, count: matchingCount)
                        }
                    }
                } else {
                    Text("Select Preview to see how many messages match. No messages will change.")
                        .foregroundStyle(.secondary)
                }
            }
            .frame(maxWidth: .infinity, alignment: .leading)
            .padding(7)
        } label: {
            Label(state.result == nil ? "Preview" : "Result", systemImage: "tray").font(.headline)
        }
    }

    private var footer: some View {
        HStack {
            Spacer()
            Button(state.preview == nil ? "Preview" : "Refresh preview") { startPreview() }
                .buttonStyle(.bordered)
                .keyboardShortcut(.defaultAction)
                .disabled(dateArgument == nil || state.activity != nil)
            Button(plannedCount == 0 ? "Move…" : "Move (\(plannedCount))…") { state.confirming = true }
                .buttonStyle(.borderedProminent)
                .disabled(plannedCount == 0 || state.activity != nil || mass.plan != nil || mass.checkpointUnreadable)
        }
        .controlSize(.large)
        .padding(.horizontal, 24)
        .padding(.vertical, 15)
    }

    private func detail(_ label: String, _ value: String) -> some View {
        LabeledContent(label) {
            Text(value).fontWeight(.medium).textSelection(.enabled)
        }
    }

    private func refreshInboxCount() async {
        if let result = try? await Backend.run(["inbox-count"]), !Task.isCancelled {
            state.inboxCount = Int(result)
        }
    }

    private func startPreview() {
        guard let dateArgument, state.activity == nil else { return }
        let route = state.destination?.id ?? ""
        resetPreview()
        state.activity = "Checking Inbox in Outlook…"
        Task {
            defer { state.activity = nil }
            do {
                let snapshot = try await TransferSnapshot(Backend.run(["snapshot-preview", dateArgument, route]))
                let preview = try Preview(snapshot.summary)
                state.snapshot = snapshot
                state.preview = preview
            } catch {
                state.error = error.localizedDescription
            }
            await refreshInboxCount()
        }
    }

    private func startMove() {
        guard let snapshot = state.snapshot, let preview = state.preview, plannedCount > 0,
              state.activity == nil, mass.plan == nil, !mass.checkpointUnreadable else { return }
        onMove()
        let count = plannedCount
        resetPreview()
        state.activity = "Preparing transfer plan…"
        Task {
            defer { state.activity = nil }
            await mass.start(using: .local, snapshot: snapshot, previewCount: preview.count,
                             limit: .total, count: count, destination: preview.destination)
            await refreshInboxCount()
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

    private func resetPreview() {
        state.preview = nil
        state.snapshot = nil
        state.result = nil
        state.error = nil
    }

    private func openOutlook() {
        guard let url = NSWorkspace.shared.urlForApplication(withBundleIdentifier: "com.microsoft.Outlook") else { return }
        NSWorkspace.shared.openApplication(at: url, configuration: .init())
    }
}
#endif

@MainActor
private final class FolderPickerState: ObservableObject {
    @Published var search = ""
    @Published var selection: String?
    @Published var checked: Set<String>
    @Published var folders: [LocalFolder] = []
    @Published var loading = true
    @Published var error: String?

    init(selection: String?, checked: Set<String>) {
        self.selection = selection
        self.checked = checked
    }
}

struct FolderPicker: View {
    @Environment(\.dismiss) private var dismiss
    @StateObject private var state: FolderPickerState
    let openOutlook: () -> Void
    let onSelect: (LocalFolder) -> Void
    let onSelectMany: (([LocalFolder]) -> Void)?
    let title: String
    let help: String
    let emptyMessage: String
    let loadCommand: String
    let backend: ArchiveBackend

    init(initialSelection: String?,
         title: String = "Folder under On My Computer",
         help: String = "Choose an existing folder. Create new folders in Outlook, then refresh this list.",
         emptyMessage: String = "No local mail folders yet. Create one in Outlook, then select Refresh.",
         loadCommand: String = "gui-folders",
         backend: ArchiveBackend = .local,
         initialChecked: Set<String> = [],
         onSelectMany: (([LocalFolder]) -> Void)? = nil,
         openOutlook: @escaping () -> Void,
         onSelect: @escaping (LocalFolder) -> Void = { _ in }) {
        _state = StateObject(wrappedValue: FolderPickerState(selection: initialSelection, checked: initialChecked))
        self.openOutlook = openOutlook
        self.onSelect = onSelect
        self.onSelectMany = onSelectMany
        self.title = title
        self.help = help
        self.emptyMessage = emptyMessage
        self.loadCommand = loadCommand
        self.backend = backend
    }

    private var visibleFolders: [LocalFolder] {
        let query = state.search.trimmingCharacters(in: .whitespacesAndNewlines)
        return query.isEmpty ? state.folders : state.folders.filter { $0.path.localizedCaseInsensitiveContains(query) }
    }

    private var chosenFolder: LocalFolder? { visibleFolders.first { $0.id == state.selection } }
    private var checkedFolders: [LocalFolder] { state.folders.filter { state.checked.contains($0.id) } }

    var body: some View {
        VStack(alignment: .leading, spacing: 14) {
            Label(title, systemImage: "folder")
                .font(.headline)
            Text(help)
                .foregroundStyle(.secondary)
                .fixedSize(horizontal: false, vertical: true)
            TextField("Search by name or path", text: $state.search)
                .disabled(state.loading || state.folders.isEmpty)
            Group {
                if state.loading {
                    ProgressView("Loading folders…").controlSize(.small)
                } else if let error = state.error {
                    Label(error, systemImage: "exclamationmark.triangle").foregroundStyle(.red)
                } else if state.folders.isEmpty {
                    Text(emptyMessage)
                        .foregroundStyle(.secondary)
                } else if visibleFolders.isEmpty {
                    Text("No folders match the search.").foregroundStyle(.secondary)
                } else if onSelectMany != nil {
                    List(visibleFolders) { folder in
                        Toggle(isOn: Binding(
                            get: { state.checked.contains(folder.id) },
                            set: { checked in
                                if checked { state.checked.insert(folder.id) }
                                else { state.checked.remove(folder.id) }
                            }
                        )) {
                            Text(folder.displayName).fixedSize(horizontal: false, vertical: true)
                        }
                        .toggleStyle(.checkbox)
                    }
                    .listStyle(.bordered)
                } else {
                    List(visibleFolders, selection: $state.selection) { folder in
                        Label(folder.displayName, systemImage: "folder")
                            .fixedSize(horizontal: false, vertical: true)
                            .tag(folder.id)
                    }
                    .listStyle(.bordered)
                }
            }
            .frame(maxWidth: .infinity, maxHeight: .infinity, alignment: .topLeading)

            if onSelectMany != nil {
                Text("Selected: \(checkedFolders.count)").font(.callout).foregroundStyle(.secondary)
            }
            HStack {
                Button("Open Outlook", action: openOutlook)
                Button("Refresh") {
                    state.loading = true
                    Task { await loadFolders() }
                }
                .disabled(state.loading)
                Spacer()
                Button("Cancel") { dismiss() }.keyboardShortcut(.cancelAction)
                Button("Choose") {
                    if let onSelectMany {
                        guard !checkedFolders.isEmpty else { return }
                        onSelectMany(checkedFolders)
                    } else {
                        guard let chosenFolder else { return }
                        onSelect(chosenFolder)
                    }
                    dismiss()
                }
                .buttonStyle(.borderedProminent)
                .keyboardShortcut(.defaultAction)
                .disabled(state.loading || (onSelectMany == nil ? chosenFolder == nil : checkedFolders.isEmpty))
            }
        }
        .padding(20)
        .frame(width: 570, height: 430)
        .task { await loadFolders() }
    }

    private func loadFolders() async {
        defer { state.loading = false }
        state.error = nil
        do {
            state.folders = try await LocalFolder.parse(Backend.run([loadCommand], using: backend))
            if !state.folders.contains(where: { $0.id == state.selection }) { state.selection = nil }
        } catch {
            state.folders = []
            state.error = error.localizedDescription
        }
    }
}
