import AppKit
import SwiftUI
import UniformTypeIdentifiers

enum PSTImport {
    static func validate(_ url: URL) throws {
        guard url.isFileURL, url.pathExtension.lowercased() == "pst" else {
            throw ArchiveError(message: "Choose a local .pst file.")
        }
        let attributes = try url.resourceValues(forKeys: [.isRegularFileKey, .fileSizeKey])
        guard attributes.isRegularFile == true, (attributes.fileSize ?? 0) >= 512 else {
            throw ArchiveError(message: "The PST file is empty, incomplete, or unavailable.")
        }
        let handle = try FileHandle(forReadingFrom: url)
        defer { try? handle.close() }
        let header = try handle.read(upToCount: 10)
        guard let header, header.count == 10,
              header.prefix(4).elementsEqual([0x21, 0x42, 0x44, 0x4E]),
              header.suffix(2).elementsEqual([0x53, 0x4D]) else {
            throw ArchiveError(message: "This does not look like an Outlook PST. Check that the entire file was copied from Windows.")
        }
    }

    static func run(_ url: URL) async throws {
        try validate(url)
        guard let script = Bundle.main.url(forResource: "outlook-pst-import", withExtension: "scpt") else {
            throw ArchiveError(message: "The PST importer is missing. Reinstall the application from the ZIP.")
        }
        let result = try await Backend.runProcess(URL(fileURLWithPath: "/usr/bin/osascript"), arguments: [script.path, url.path])
        guard result == "PST_IMPORTED" else {
            throw ArchiveError(message: "Outlook did not confirm the import. Check On My Computer before trying again.")
        }
    }
}

@MainActor
final class PSTImportState: ObservableObject {
    @Published var archive: URL?
    @Published var importing = false
    @Published var confirming = false
    @Published var result: String?
    @Published var error: String?
}

struct PSTImportWindow: View {
    @ObservedObject var state: PSTImportState
    var onImport: () -> Void

    var body: some View {
        VStack(spacing: 0) {
            ScrollView {
                VStack(alignment: .leading, spacing: 18) {
                    Label("Import a PST archive", systemImage: "tray.and.arrow.down")
                        .font(.title.bold())
                    Text("Classic Outlook for Windows → On My Computer in Outlook for Mac")
                        .foregroundStyle(.secondary)
                    GroupBox("Archive file") {
                        HStack(spacing: 12) {
                            VStack(alignment: .leading, spacing: 4) {
                                Text(state.archive?.lastPathComponent ?? "No file selected")
                                    .font(.headline)
                                if let archive = state.archive {
                                    Text(archive.path)
                                        .font(.caption)
                                        .foregroundStyle(.secondary)
                                        .textSelection(.enabled)
                                }
                            }
                            Spacer()
                            Button("Choose PST…", action: chooseArchive)
                                .disabled(state.importing)
                        }
                        .padding(7)
                    }
                    Label("Classic Outlook imports the archive under On My Computer. It does not delete the PST. Importing the same file twice can create duplicates.", systemImage: "info.circle")
                        .foregroundStyle(.secondary)
                        .fixedSize(horizontal: false, vertical: true)
                    if state.importing {
                        ProgressView("Outlook is importing the archive. Large files can take several minutes.")
                    }
                    if let result = state.result {
                        Label(result, systemImage: "checkmark.circle").textSelection(.enabled)
                    }
                    if let error = state.error {
                        Label(error, systemImage: "exclamationmark.triangle")
                            .foregroundStyle(.red).textSelection(.enabled)
                    }
                    if !state.importing {
                        Link("Microsoft's manual import guide", destination: URL(string: "https://support.microsoft.com/en-us/outlook/import-a-pst-file-into-outlook-for-mac-from-outlook-for-windows")!)
                    }
                }
                .padding(24)
                .frame(maxWidth: .infinity, alignment: .leading)
            }
            Divider()
            HStack {
                Spacer()
                Button("Import…") { state.confirming = true }
                    .buttonStyle(.borderedProminent)
                    .disabled(state.archive == nil || state.importing)
            }
            .controlSize(.large)
            .padding(.horizontal, 24)
            .padding(.vertical, 15)
        }
        .frame(minWidth: 590, minHeight: 550)
        .alert("Import PST into Outlook?", isPresented: $state.confirming) {
            Button("Cancel", role: .cancel) {}
            Button("Import", action: startImport)
        } message: {
            Text("“\(state.archive?.lastPathComponent ?? "")” will be imported under On My Computer.")
        }
    }

    private func chooseArchive() {
        let panel = NSOpenPanel()
        panel.canChooseDirectories = false
        panel.allowsMultipleSelection = false
        panel.allowedContentTypes = [UTType(filenameExtension: "pst") ?? .data]
        panel.message = "Choose a PST exported by classic Outlook for Windows."
        guard panel.runModal() == .OK, let url = panel.url else { return }
        state.result = nil
        state.error = nil
        state.archive = nil
        do {
            try PSTImport.validate(url)
            state.archive = url
        } catch {
            state.error = error.localizedDescription
        }
    }

    private func startImport() {
        guard let archive = state.archive, !state.importing else { return }
        state.importing = true
        state.result = nil
        state.error = nil
        onImport()
        Task {
            defer { state.importing = false }
            do {
                try await PSTImport.run(archive)
                state.result = "Outlook confirmed the import. Open On My Computer to check the folders and messages."
                state.archive = nil
            } catch {
                state.error = "\(error.localizedDescription)\nMake sure classic Outlook is open. If the import already started, check On My Computer before retrying."
            }
        }
    }
}
