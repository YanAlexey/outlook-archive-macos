-- New Outlook: print a date query for the folder you choose in Outlook.
-- Legacy Outlook: preview or move messages from the default account's Inbox.
property archiveName : "Local Archive"
property localRootLabel : "On My Computer"
property usageText : "Usage:" & linefeed & ¬
	"  osascript ./outlook-local-archive.applescript new 365" & linefeed & ¬
	"  osascript ./outlook-local-archive.applescript legacy 365" & linefeed & ¬
	"  osascript ./outlook-local-archive.applescript legacy 365 --apply 1" & linefeed & ¬
	"365 is the age in calendar days; 1 is the maximum number of messages per run."

on run argv
	set argCount to count of argv
	if argCount is 0 then return usageText
	if argCount is 1 and item 1 of argv is "--help" then return usageText
	if argCount is 1 and item 1 of argv is "gui-folders" then return my localFolderList()
	if argCount is 5 and item 1 of argv is "mass-plan" then
		set planData to my prepareLegacy(my cutoffForFilter(item 2 of argv), item 4 of argv)
		considering case
			if (my planToken(planData)) is not item 3 of argv then error "The message list changed. Refresh the preview. No messages were moved."
		end considering
		return my massManifestLocal(planData, my positiveInteger(item 5 of argv, 100000))
	end if
	if argCount is 4 and item 1 of argv is "mass-batch" then return my runMassBatchLocal(item 2 of argv, item 3 of argv, item 4 of argv)
	if argCount is 1 and item 1 of argv is "inbox-count" then
		tell application "Microsoft Outlook"
			set inboxFolder to get inbox of default account
			return count of messages of inboxFolder
		end tell
	end if
	if argCount is 3 and item 1 of argv is in {"gui-preview", "snapshot-preview"} then
		set planData to my prepareLegacy(my cutoffForFilter(item 2 of argv), item 3 of argv)
		set summaryText to my joinText({my planToken(planData), my cleanField(sourceLabel of planData), ¬
			date string of (cutoffValue of planData), (count of (matchedIDs of planData)) as text, destLabel of planData}, ASCII character 31)
		if item 1 of argv is "snapshot-preview" then return summaryText & (ASCII character 30) & my massManifestLocal(planData, count of matchedIDs of planData)
		return summaryText
	end if
	if argCount is 5 and item 1 of argv is "gui-apply" then
		set batchLimit to my positiveInteger(item 3 of argv, 2147483647)
		set planData to my prepareLegacy(my cutoffForFilter(item 2 of argv), item 5 of argv)
		if (my planToken(planData)) is not item 4 of argv then ¬
			error "The message list or Outlook settings changed. Refresh the preview. No messages were moved."
		return my moveLegacy(planData, batchLimit)
	end if
	set commandName to item 1 of argv
	if (argCount is 5 and commandName is "gui-list") or (argCount is 6 and commandName is "gui-read") then
		set batchLimit to my positiveInteger(item 3 of argv, 2147483647)
		set planData to my prepareLegacy(my cutoffForFilter(item 2 of argv), item 5 of argv)
		considering case
			if (my planToken(planData)) is not item 4 of argv then error "The batch changed. Close the list and refresh the preview."
		end considering
		set readingIndex to 0
		if commandName is "gui-read" then set readingIndex to my positiveInteger(item 6 of argv, 2147483647)
		return my inspectLegacy(planData, batchLimit, readingIndex)
	end if
	if argCount is not 2 and argCount is not 4 then error usageText

	set outlookMode to item 1 of argv
	set ageDays to my positiveInteger(item 2 of argv, 36500)
	if outlookMode is "new" and argCount is 2 then
		-- The AQS range is inclusive. End it the day before the cutoff.
		set lastDay to do shell script ("/bin/date -v-" & (ageDays + 1) & "d +%m/%d/%Y")
		if (text -4 thru -1 of lastDay as integer) < 1970 then error "The search cutoff is earlier than 01/01/1970."
		return "Received:01/01/1970.." & lastDay
	end if
	if outlookMode is not "legacy" then error usageText

	set batchLimit to 0
	if argCount is 4 then
		if item 3 of argv is not "--apply" then error usageText
		set batchLimit to my positiveInteger(item 4 of argv, 2147483647)
	end if

	return my archiveLegacy(my cutoffForAge(ageDays), batchLimit)
end run

on massManifestLocal(planData, maxCount)
	set cutoffDate to cutoffValue of planData
	set selectedRoute to destRoute of planData
	if selectedRoute is "" then set selectedRoute to "-"
	set esc to ASCII character 31
	set rows to {my joinText({sourceID of planData, rootID of planData, my cleanField(sourceLabel of planData), year of cutoffDate, ((month of cutoffDate) as integer), day of cutoffDate}, esc), ¬
		my joinText({"F", selectedRoute, destID of planData, destLabel of planData}, esc)}
	set messageIDs to matchedIDs of planData
	if maxCount < (count of messageIDs) then set messageIDs to items 1 thru maxCount of messageIDs
	repeat with messageID in messageIDs
		set end of rows to my joinText({"M", "1", contents of messageID, "0"}, esc)
	end repeat
	return my joinText(rows, ASCII character 30)
end massManifestLocal

on runMassBatchLocal(identityText, folderText, itemsText)
	set esc to ASCII character 31
	set {savedInbox, savedRoot, savedAccount, cutoffYear, cutoffMonth, cutoffDay} to my splitText(identityText, esc)
	set {selectedRoute, savedTarget, savedPath} to my splitText(folderText, esc)
	if selectedRoute is "-" then set selectedRoute to ""
	set cutoffDate to my calendarMidnight({cutoffYear, cutoffMonth, cutoffDay})
	set itemsList to my splitText(itemsText, ASCII character 30)
	if (count of itemsList) > 50 then error "Invalid batch size."
	set movedCount to 0
	set skippedCount to 0
	set moveIssued to false
	with timeout of 600 seconds
		try
			tell application "Microsoft Outlook"
				set sourceAccount to get default account
				set sourceFolder to get inbox of sourceAccount
				set sourceFolderID to get id of sourceFolder
				set currentRoot to get on my computer
				considering case
					if (sourceFolderID as text) is not savedInbox or ((get id of currentRoot) as text) is not savedRoot or ¬
						my cleanField(get name of sourceAccount) is not savedAccount then error "The Outlook profile or source changed."
				end considering
				set destination to my resolveLocalFolder(currentRoot, selectedRoute)
				considering case
					if ((folderKey of destination) as text) is not savedTarget or (folderPath of destination) is not savedPath then error "The destination folder changed."
				end considering
				set targetFolder to folderRef of destination
				repeat with rowRef in itemsList
					set moveIssued to false
					set msgID to (item 2 of my splitText(contents of rowRef, esc)) as integer
					set currentMessage to message id msgID of sourceFolder
					if not (exists currentMessage) then
						set skippedCount to skippedCount + 1
					else if (get id of folder of currentMessage) is not sourceFolderID or (get time received of currentMessage) ≥ cutoffDate then
						set skippedCount to skippedCount + 1
					else
						set moveIssued to true
						move currentMessage to targetFolder
						set movedCount to movedCount + 1
						set moveIssued to false
					end if
				end repeat
			end tell
		on error errText number errNumber
			set statusText to "retry"
			if moveIssued then set statusText to "paused"
			return my joinText({statusText, movedCount, skippedCount, my cleanField(errText) & " (code " & errNumber & ")"}, esc)
		end try
	end timeout
	return my joinText({"ok", movedCount, skippedCount}, esc)
end runMassBatchLocal

on cutoffForFilter(filterText)
	set includeDay to filterText starts with "through:"
	if includeDay or filterText starts with "date:" then
		try
			set firstCharacter to 6
			if includeDay then set firstCharacter to 9
			set dateText to text firstCharacter thru -1 of filterText
			set dateArgument to quoted form of (dateText & " 12:00:00")
			set checkedDate to do shell script ("/bin/date -j -f '%Y-%m-%d %H:%M:%S' " & dateArgument & " '+%Y-%m-%d'")
			if checkedDate is not dateText then error "Invalid date"
		on error
			error "Choose a valid date."
		end try
		if dateText > (do shell script "/bin/date '+%Y-%m-%d'") then error "The date cannot be in the future."
		if includeDay then set dateText to do shell script ("/bin/date -j -v+1d -f '%Y-%m-%d %H:%M:%S' " & dateArgument & " '+%Y-%m-%d'")
		return my calendarMidnight(my splitText(dateText, "-"))
	end if
	return my cutoffForAge(my positiveInteger(filterText, 36500))
end cutoffForFilter

on cutoffForAge(ageDays)
	return my calendarMidnight(words of (do shell script ("/bin/date -v-" & ageDays & "d '+%Y %m %d'")))
end cutoffForAge

on calendarMidnight(dateParts)
	set cutoffDate to current date
	set time of cutoffDate to 43200
	set day of cutoffDate to 1
	set year of cutoffDate to (item 1 of dateParts as integer)
	set month of cutoffDate to (item 2 of dateParts as integer)
	set day of cutoffDate to (item 3 of dateParts as integer)
	set time of cutoffDate to 0
	return cutoffDate
end calendarMidnight

on positiveInteger(rawValue, upperLimit)
	if (count of characters of rawValue) is 0 then error usageText
	repeat with digitChar in characters of rawValue
		if "0123456789" does not contain (contents of digitChar) then error usageText
	end repeat
	try
		set parsedValue to rawValue as integer
	on error
		error usageText
	end try
	if parsedValue < 1 or parsedValue > upperLimit then ¬
		error ("Expected a value from 1 to " & upperLimit & ".")
	return parsedValue
end positiveInteger

on joinText(valuesList, separatorText)
	set savedDelimiters to AppleScript's text item delimiters
	set AppleScript's text item delimiters to separatorText
	set joinedText to valuesList as text
	set AppleScript's text item delimiters to savedDelimiters
	return joinedText
end joinText

on splitText(inputText, separatorsList)
	set savedDelimiters to AppleScript's text item delimiters
	set AppleScript's text item delimiters to separatorsList
	set parts to text items of inputText
	set AppleScript's text item delimiters to savedDelimiters
	return parts
end splitText

on cleanField(valueText)
	return my joinText(my splitText(valueText, {ASCII character 30, ASCII character 31, return, linefeed}), " ")
end cleanField

on localFolderList()
	with timeout of 120 seconds
		tell application "Microsoft Outlook" to set localRoot to get on my computer
		set folderRows to {}
		my collectLocalFolders(localRoot, "", localRootLabel, folderRows)
		return my joinText(folderRows, ASCII character 30)
	end timeout
end localFolderList

on collectLocalFolders(parentFolder, parentRoute, parentPath, folderRows)
	tell application "Microsoft Outlook"
		set childFolders to get every mail folder of parentFolder
		repeat with childFolder in childFolders
			set childID to (get id of childFolder) as text
			set childName to my cleanField(get name of childFolder)
			set childPath to parentPath & " → " & childName
			set childRoute to childID
			if parentRoute is not "" then set childRoute to parentRoute & ":" & childID
			set mailCount to count of messages of childFolder
			set end of folderRows to childRoute & (ASCII character 31) & childPath & (ASCII character 31) & mailCount
			my collectLocalFolders(contents of childFolder, childRoute, childPath, folderRows)
		end repeat
	end tell
end collectLocalFolders

on resolveLocalFolder(localRoot, selectedRoute)
	set targetName to my archiveName
	set pathLabel to my localRootLabel
	tell application "Microsoft Outlook"
		if selectedRoute is "" then
			set targets to get every mail folder of localRoot whose name is targetName
			if (count of targets) is not 1 then ¬
				error ("Select an existing folder under On My Computer or create “" & targetName & "”.")
			set targetFolder to item 1 of targets
			return {folderRef:targetFolder, folderKey:(get id of targetFolder), folderPath:pathLabel & " → " & targetName}
		end if
		set targetFolder to localRoot
		repeat with idText in my splitText(selectedRoute, ":")
			set childID to (contents of idText) as integer
			set targets to get every mail folder of targetFolder whose id is childID
			if (count of targets) is not 1 then ¬
				error "The destination folder no longer exists at the selected path under On My Computer. Select it again."
			set targetFolder to item 1 of targets
			set pathLabel to pathLabel & " → " & my cleanField(get name of targetFolder)
		end repeat
		return {folderRef:targetFolder, folderKey:(get id of targetFolder), folderPath:pathLabel}
	end tell
end resolveLocalFolder

on prepareLegacy(cutoffDate, selectedRoute)
	with timeout of 600 seconds
		tell application "Microsoft Outlook"
			try
				set sourceAccount to get default account
				set sourceAccountName to get name of sourceAccount
				set sourceFolder to get inbox of sourceAccount
				set sourceFolderID to get id of sourceFolder
				set localRoot to get on my computer
				set localRootID to get id of localRoot
			on error errText number errNumber
				error ("Outlook did not provide access to mail folders. Classic Outlook and macOS Automation permission are required. Outlook: " & errText) number errNumber
			end try
			if localRootID is sourceFolderID then error "The source is the same as the local folder."
			set destination to my resolveLocalFolder(localRoot, selectedRoute)
			set targetFolderID to folderKey of destination
			if targetFolderID is sourceFolderID or targetFolderID is localRootID then error "Choose a different local mail folder."
			set candidateRows to my oldestInboxRows(sourceFolder, cutoffDate)
		end tell
	end timeout
	set candidateIDs to {}
	repeat with sortRow in candidateRows
		set end of candidateIDs to (item 2 of my splitText(contents of sortRow, tab)) as integer
	end repeat
	return {sourceLabel:sourceAccountName, sourceRef:sourceFolder, sourceID:sourceFolderID, rootID:localRootID, ¬
		destID:targetFolderID, destRoute:selectedRoute, destLabel:(folderPath of destination), cutoffValue:cutoffDate, ¬
		matchedIDs:candidateIDs, orderedKeys:my joinText(candidateRows, linefeed)}
end prepareLegacy

on oldestInboxRows(sourceFolder, cutoffDate)
	set dateRows to {}
	with timeout of 600 seconds
	tell application "Microsoft Outlook"
		set candidateIDs to get id of every message of sourceFolder whose time received < cutoffDate
		repeat with idRef in candidateIDs
			set msgID to contents of idRef
			set receivedDate to get time received of message id msgID of sourceFolder
			if receivedDate is missing value or receivedDate ≥ cutoffDate then error "The message list changed. Refresh the preview."
			set end of dateRows to ((receivedDate - cutoffDate) as text) & tab & msgID
		end repeat
	end tell
	end timeout
	if dateRows is {} then return {}
	return paragraphs of my planFileResult(my joinText(dateRows, linefeed), "LC_ALL=C /usr/bin/sort -n")
end oldestInboxRows

on inspectLegacy(planData, batchLimit, readingIndex)
	set sourceFolder to sourceRef of planData
	set expectedFolder to sourceID of planData
	set candidateIDs to matchedIDs of planData
	set batchCount to count of candidateIDs
	if batchCount > batchLimit then set batchCount to batchLimit
	if readingIndex > batchCount then error "The message is not in this batch."
	set firstIndex to 1
	set lastIndex to batchCount
	if readingIndex > 0 then
		set firstIndex to readingIndex
		set lastIndex to readingIndex
	end if
	set rows to {}
	with timeout of 60 seconds
		tell application "Microsoft Outlook"
			repeat with msgIndex from firstIndex to lastIndex
				set msgID to item msgIndex of candidateIDs
				set currentMessage to message id msgID of sourceFolder
				if not (exists currentMessage) then error "The message was not found. Refresh the preview."
				if (get id of folder of currentMessage) is not expectedFolder then error "The message moved. Refresh the preview."
				if readingIndex > 0 then
					set bodyText to get plain text content of currentMessage
					if bodyText is missing value then return ""
					return bodyText
				end if
				set authorText to ""
				try
					set authorText to get address of sender of currentMessage
				end try
				set end of rows to my joinText({my cleanField(get subject of currentMessage), my cleanField(authorText), ¬
					my cleanField((get time received of currentMessage) as text), my cleanField(get name of sourceFolder)}, ASCII character 31)
			end repeat
		end tell
	end timeout
	return my joinText(rows, ASCII character 30)
end inspectLegacy

on planToken(planData)
	set cutoffDate to cutoffValue of planData
	set tokenText to ((sourceID of planData) as text) & ":" & (rootID of planData) & ":" & (destID of planData) & ¬
		":" & ((year of cutoffDate) as integer) & ":" & ((month of cutoffDate) as integer) & ":" & (day of cutoffDate)
	set candidateIDs to matchedIDs of planData
	set tokenText to tokenText & ":" & (count of candidateIDs) & "|" & (destRoute of planData) & "|" & (destLabel of planData)
	return word 1 of my planFileResult(tokenText & linefeed & (orderedKeys of planData), "/usr/bin/shasum -a 256")
end planToken

on planFileResult(inputText, commandText)
	set digestPath to do shell script "/usr/bin/mktemp -t outlook-archive-plan"
	set fileHandle to missing value
	try
		set fileHandle to open for access (POSIX file digestPath) with write permission
		write inputText to fileHandle as «class utf8»
		close access fileHandle
		set fileHandle to missing value
		set commandOutput to do shell script (commandText & " < " & quoted form of digestPath)
	on error errText number errNumber
		if fileHandle is not missing value then close access fileHandle
		do shell script ("/bin/rm -f " & quoted form of digestPath)
		error errText number errNumber
	end try
	do shell script ("/bin/rm -f " & quoted form of digestPath)
	return commandOutput
end planFileResult

on archiveLegacy(cutoffDate, batchLimit)
	set planData to my prepareLegacy(cutoffDate, "")
	set matchCount to count of (matchedIDs of planData)
	set summaryText to "Inbox: " & (sourceLabel of planData) & linefeed & ¬
		"Received before: " & (date string of cutoffDate) & linefeed & ¬
		"Destination: " & (destLabel of planData) & linefeed & "Found: " & matchCount
	if batchLimit is 0 or matchCount is 0 then return summaryText & linefeed & "No messages were moved."

	set moveCount to matchCount
	if moveCount > batchLimit then set moveCount to batchLimit
	display dialog (summaryText & linefeed & linefeed & "Move up to " & moveCount & " messages?" & linefeed & ¬
		"After sync, messages will disappear from Inbox in Exchange on the web. The local archive is available only on this Mac.") ¬
		with title "Outlook Local Archive" buttons {"Cancel", "Move"} ¬
		default button "Cancel" cancel button "Cancel" with icon caution
	return summaryText & linefeed & (my moveLegacy(planData, batchLimit))
end archiveLegacy

on moveLegacy(planData, batchLimit)
	set sourceFolder to sourceRef of planData
	set sourceFolderID to sourceID of planData
	set localRootID to rootID of planData
	set targetFolderID to destID of planData
	set selectedRoute to destRoute of planData
	set selectedPath to destLabel of planData
	set cutoffDate to cutoffValue of planData
	set candidateIDs to matchedIDs of planData
	set moveCount to count of candidateIDs
	if moveCount > batchLimit then set moveCount to batchLimit
	set movedCount to 0
	set skippedCount to 0
	with timeout of 120 seconds
		tell application "Microsoft Outlook"
			repeat with msgIndex from 1 to moveCount
				set msgID to item msgIndex of candidateIDs
				try
					set currentRoot to get on my computer
					if (get id of currentRoot) is not localRootID then error "On My Computer changed."
					set destination to my resolveLocalFolder(currentRoot, selectedRoute)
					if (folderKey of destination) is not targetFolderID or (folderPath of destination) is not selectedPath then ¬
						error "The destination folder changed."
					set targetFolder to folderRef of destination
					set currentMessage to message id msgID of sourceFolder
					if not (exists currentMessage) then
						set skippedCount to skippedCount + 1
					else if (get id of folder of currentMessage) is not sourceFolderID or ¬
						(get time received of currentMessage) ≥ cutoffDate then
						set skippedCount to skippedCount + 1
					else
						move currentMessage to targetFolder
						set movedCount to movedCount + 1
					end if
				on error errText
					error ("Transfer stopped. Outlook confirmed moves for " & movedCount & ¬
						" messages. Check the archive and source before retrying. Outlook: " & errText)
				end try
			end repeat
		end tell
	end timeout
	return "Messages accepted for transfer by Outlook: " & movedCount & ¬
		". Skipped: " & skippedCount & "." & linefeed & "Check messages and attachments in “" & selectedPath & "”."
end moveLegacy
