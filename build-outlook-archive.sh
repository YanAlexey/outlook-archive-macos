#!/bin/bash
set -euo pipefail

if [[ $# -ne 1 || "$1" != *.app || -e "$1" || -L "$1" ]]; then
    echo "Usage: bash $0 /path/to/new-bundle.app (must not exist)" >&2
    exit 2
fi

src="$(cd -- "$(dirname -- "$0")" && pwd)"
contents="$1/Contents"
mkdir -p "$contents/MacOS" "$contents/Resources"
build_work="$(/usr/bin/mktemp -d "${TMPDIR:-/tmp}/outlook-build.XXXXXX")"
trap 'rm -rf -- "$build_work"' EXIT

/usr/bin/swiftc -target arm64-apple-macos15.0 -swift-version 5 -D UNIFIED_ARCHIVE -O -parse-as-library \
    "$src/outlook-local-archive-ui.swift" "$src/outlook-structured-archive-ui.swift" "$src/outlook-archive-ui.swift" \
    "$src/outlook-pst-import-ui.swift" \
    "$src/outlook-mass-transfer.swift" \
    -o "$contents/MacOS/OutlookArchive"
/usr/bin/osacompile -o "$contents/Resources/outlook-local-archive.scpt" "$src/outlook-local-archive.applescript"
/usr/bin/osacompile -o "$contents/Resources/outlook-structured-archive.scpt" "$src/outlook-structured-archive.applescript"
/usr/bin/osacompile -o "$contents/Resources/outlook-pst-import.scpt" "$src/outlook-pst-import.applescript"

mkdir "$build_work/Archive.iconset"
/usr/bin/swift "$src/draw-outlook-archive-icon.swift" "$build_work/Archive.iconset"
/usr/bin/iconutil -c icns "$build_work/Archive.iconset" -o "$contents/Resources/Archive.icns"

cat > "$contents/Info.plist" <<'PLIST'
<?xml version="1.0" encoding="UTF-8"?>
<!DOCTYPE plist PUBLIC "-//Apple//DTD PLIST 1.0//EN" "https://www.apple.com/DTDs/PropertyList-1.0.dtd">
<plist version="1.0">
<dict>
    <key>CFBundleIdentifier</key><string>local.outlook-archive.global</string>
    <key>CFBundleName</key><string>Outlook Archive Global</string>
    <key>CFBundleDisplayName</key><string>Outlook Archive Global</string>
    <key>CFBundleExecutable</key><string>OutlookArchive</string>
    <key>CFBundlePackageType</key><string>APPL</string>
    <key>CFBundleIconFile</key><string>Archive.icns</string>
    <key>CFBundleShortVersionString</key><string>2.21</string>
    <key>CFBundleVersion</key><string>32</string>
    <key>LSMinimumSystemVersion</key><string>15.0</string>
    <key>NSHighResolutionCapable</key><true/>
    <key>NSAppleEventsUsageDescription</key>
    <string>Access to classic Outlook is required to preview messages, move mail, and import archives after confirmation.</string>
</dict>
</plist>
PLIST

/usr/bin/plutil -lint "$contents/Info.plist"
/usr/bin/codesign --force --sign - "$1"
/usr/bin/codesign --verify --deep --strict "$1"
