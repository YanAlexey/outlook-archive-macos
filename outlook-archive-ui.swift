import SwiftUI

enum ArchiveBrand {
    static let accent = Color(red: 0.02, green: 0.36, blue: 0.51)
}

@main
struct OutlookArchiveApp: App {
    var body: some Scene {
        Window("Outlook Archive Global", id: "outlook-archive-global") {
            UnifiedArchiveWindow()
        }
        .defaultSize(width: 680, height: 765)
    }
}

private struct UnifiedArchiveWindow: View {
    private enum Mode: Hashable {
        case singleFolder, preserveStructure, importPST
    }

    @StateObject private var selection = ModeSelection()
    @StateObject private var local = ArchiveState()
    @StateObject private var structured = BranchArchiveState()
    @StateObject private var pstImport = PSTImportState()

    @MainActor
    private final class ModeSelection: ObservableObject {
        @Published var mode = Mode.singleFolder
    }

    var body: some View {
        VStack(spacing: 0) {
            HStack(spacing: 4) {
                modeButton("Single folder", icon: "folder", mode: .singleFolder)
                modeButton("Preserve folder structure", icon: "folder.badge.gearshape", mode: .preserveStructure)
                modeButton("Import PST", icon: "tray.and.arrow.down", mode: .importPST)
            }
            .padding(4)
            .background(.quaternary.opacity(0.6), in: RoundedRectangle(cornerRadius: 12))
            .accessibilityElement(children: .contain)
            .accessibilityLabel("Archive mode")
            .disabled(local.activity != nil || structured.activity != nil || pstImport.importing)
            .padding(.horizontal, 24)
            .padding(.vertical, 14)

            Divider()

            switch selection.mode {
            case .singleFolder:
                ArchiveWindow(state: local, onMove: { structured.preview = nil })
            case .preserveStructure:
                StructuredArchiveWindow(state: structured, onMove: { local.preview = nil })
            case .importPST:
                PSTImportWindow(state: pstImport, onImport: {
                    local.preview = nil
                    structured.preview = nil
                })
            }
        }
        .tint(ArchiveBrand.accent)
    }

    private func modeButton(_ title: String, icon: String, mode: Mode) -> some View {
        let selected = selection.mode == mode
        return Button {
            selection.mode = mode
        } label: {
            Label(title, systemImage: icon)
                .font(.callout.weight(.semibold))
                .foregroundStyle(selected ? Color.white : Color.primary)
                .frame(maxWidth: .infinity, minHeight: 36)
                .background(selected ? ArchiveBrand.accent : .clear, in: RoundedRectangle(cornerRadius: 9))
                .contentShape(RoundedRectangle(cornerRadius: 9))
        }
        .buttonStyle(.plain)
        .accessibilityAddTraits(selected ? .isSelected : [])
    }
}
