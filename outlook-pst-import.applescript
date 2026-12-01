on run argv
	if (count of argv) is not 1 then error "Choose one PST file."
	set archiveFile to (POSIX file (item 1 of argv)) as alias
	with timeout of 3600 seconds
		tell application id "com.microsoft.Outlook"
			activate
			set didImport to import pst archiveFile
		end tell
	end timeout
	if didImport is not true then error "Outlook did not confirm the import. Check On My Computer before retrying."
	return "PST_IMPORTED"
end run
