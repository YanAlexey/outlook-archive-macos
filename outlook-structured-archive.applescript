property archiveFolderName : "Structured Archive"
property localLabel : "On My Computer"

on run argv
	if (count of argv) = 0 then error "Open the Outlook Archive application."
	set actionName to item 1 of argv
	with timeout of 600 seconds
		if actionName = "inbox-count" and (count of argv) = 1 then
			set profileData to my outlookProfile()
			set branchData to my resolveBranch(profileData, "")
			return my directMessageCount(branchFolder of branchData)
		end if
		if actionName = "folders" and (count of argv) = 1 then
			set profileData to my outlookProfile()
			set rows to {}
			my listBranches(serverRoot of profileData, "", "", excludedIDs of profileData, rows)
			return my joined(rows, ASCII character 30)
		end if
		if actionName is "mass-plan" and (count of argv) is 6 then
			set planData to my preparePlan(my cutoffForFilter(item 2 of argv), my requestedLimit(item 3 of argv), item 4 of argv)
			considering case
				if (my planToken(planData)) is not item 5 of argv then error "The message list changed. Refresh the preview. No messages were moved."
			end considering
			set transferSetting to item 6 of argv
			set selectedRecords to orderedRows of planData
			if transferSetting starts with "folders:" then
				set selectedRecords to my limitFolderRows(planData, text 9 thru -1 of transferSetting)
			else
				set maxCount to my requestedLimit(transferSetting)
				if maxCount > 0 and maxCount < (count of selectedRecords) then set selectedRecords to items 1 thru maxCount of selectedRecords
			end if
			return my massManifest(planData, selectedRecords)
		end if
		if actionName is "mass-batch" and (count of argv) is 4 then
			return my runMassBatch(item 2 of argv, item 3 of argv, item 4 of argv)
		end if
		if (actionName is in {"preview", "snapshot-preview"} and (count of argv) = 4) or (actionName = "apply" and (count of argv) is in {5, 6}) then
			set batchLimit to my requestedLimit(item 3 of argv)
			try
				set planData to my preparePlan(my cutoffForFilter(item 2 of argv), batchLimit, item 4 of argv)
			on error errText number errNumber
				if errNumber is -1712 then
					if actionName is "apply" then error "Outlook timed out while rechecking the list. The transfer did not start. Wait for Outlook and refresh the preview." number errNumber
					error "Outlook timed out while preparing the preview. No messages changed. Wait for Outlook or select a smaller folder." number errNumber
				end if
				error errText number errNumber
			end try
			if actionName = "preview" then return my previewText(planData)
			if actionName = "snapshot-preview" then return my previewText(planData) & (ASCII character 30) & my massManifest(planData, orderedRows of planData)
			considering case
				if (my planToken(planData)) is not item 5 of argv then ¬
					error "Settings or the message list changed after preview. Refresh the preview. Nothing was moved."
			end considering
			set transferLimit to 0
			if (count of argv) = 6 then
				set transferSetting to item 6 of argv
				if transferSetting starts with "folders:" then
					set orderedRows of planData to my limitFolderRows(planData, text 9 thru -1 of transferSetting)
				else
					set transferLimit to my requestedLimit(transferSetting)
				end if
			end if
			return my applyPlan(planData, transferLimit)
		end if
		if (actionName = "list-mail" and (count of argv) = 5) or (actionName is "read-mail" and (count of argv) = 6) then
			set batchLimit to my requestedLimit(item 3 of argv)
			set planData to my preparePlan(my cutoffForFilter(item 2 of argv), batchLimit, item 4 of argv)
			considering case
				if (my planToken(planData)) is not item 5 of argv then error "The batch changed. Close the list and refresh the preview."
			end considering
			set readingIndex to 0
			if actionName = "read-mail" then set readingIndex to my checkedNumber(item 6 of argv, 2147483647)
			return my inspectPlan(planData, readingIndex)
		end if
	end timeout
	error "Unknown application command."
end run

on massManifest(planData, selectedRecords)
	set profileData to profileInfo of planData
	set cutoffDate to cutoffValue of planData
	set separator to ASCII character 31
	set rows to {my joined({(serverRootID of profileData) as text, (localRootID of profileData) as text, mailboxAddress of profileData, ¬
		(year of cutoffDate) as text, ((month of cutoffDate) as integer) as text, (day of cutoffDate) as text}, separator)}
	repeat with folderJob in jobs of scanInfo of planData
		set routeNames to jobNames of folderJob
		-- Do not silently normalize a name that will be re-checked during resume.
		repeat with folderName in routeNames
			considering case
				if (contents of folderName) is not my cleanField(contents of folderName) then error "Bulk transfer does not support control characters in folder names."
			end considering
		end repeat
		set end of rows to "F" & separator & my joined({jobRoute of folderJob} & routeNames, separator)
	end repeat
	repeat with rowRef in selectedRecords
		set rowData to my decodeOrderRow(contents of rowRef)
		set sentKey to "0"
		if sentFlag of rowData then set sentKey to "1"
		set end of rows to my joined({"M", (jobIndex of rowData) as text, (messageKey of rowData) as text, sentKey}, separator)
	end repeat
	return my joined(rows, ASCII character 30)
end massManifest

on runMassBatch(identityText, foldersText, itemsText)
	try
		set profileData to my outlookProfile()
		set identityParts to my splitOn(identityText, ASCII character 31)
		set {savedServer, savedLocal, savedAccount, cutoffYear, cutoffMonth, cutoffDay} to identityParts
		considering case
			if (serverRootID of profileData as text) is not savedServer or (localRootID of profileData as text) is not savedLocal or ¬
				(mailboxAddress of profileData) is not savedAccount then error "The Outlook profile changed. Restore the original profile or remove the saved transfer."
		end considering
	on error errText number errNumber
		return my joined({"retry", "0", "0", my cleanField(errText) & " (code " & errNumber & ")"}, ASCII character 31)
	end try
	set cutoffDate to current date
	set time of cutoffDate to 43200
	set day of cutoffDate to 1
	set year of cutoffDate to cutoffYear as integer
	set month of cutoffDate to cutoffMonth as integer
	set day of cutoffDate to cutoffDay as integer
	set time of cutoffDate to 0
	set folderJobs to {}
	repeat with rowRef in my splitOn(foldersText, ASCII character 30)
		set fields to my splitOn(contents of rowRef, ASCII character 31)
		set end of folderJobs to {jobRoute:item 1 of fields, jobNames:items 2 thru -1 of fields}
	end repeat
	set itemsList to my splitOn(itemsText, ASCII character 30)
	if (count of itemsList) > 50 then error "Invalid bulk transfer batch size."
	set contexts to my emptyContexts(folderJobs)
	set localState to {createdCount:0}
	set movedCount to 0
	set skippedCount to 0
	set mayHaveMoved to false
	try
		repeat with rowRef in itemsList
			set mayHaveMoved to false
			set {folderText, msgText, sentText} to my splitOn(contents of rowRef, ASCII character 31)
			set folderIndex to folderText as integer
			set messageData to {messageKey:msgText as integer, sentFlag:(sentText is "1")}
			set contextData to my sourceContext(profileData, folderJobs, folderIndex, contexts)
			set targetFolder to targetRef of contextData
			if targetFolder is missing value then
				set targetFolder to my ensureLocalPath(localRootID of profileData, my archivePrefix(profileData) & jobNames of item folderIndex of folderJobs, localState)
				set {targetID, ignoredName} to my folderIdentity(targetFolder)
				if targetID is (sourceID of contextData) or targetID is (localRootID of profileData) then error "Invalid destination folder."
				set targetRef of contextData to targetFolder
				set item folderIndex of contexts to contextData
			end if
			set moveStatus to {issued:false}
			try
				set didMove to my moveTracked(sourceRef of contextData, sourceID of contextData, targetFolder, cutoffDate, messageData, moveStatus)
			on error errText number errNumber
				set mayHaveMoved to issued of moveStatus
				error errText number errNumber
			end try
			if didMove then
				set movedCount to movedCount + 1
			else
				set skippedCount to skippedCount + 1
			end if
		end repeat
	on error errText number errNumber
		set statusText to "retry"
		if mayHaveMoved then set statusText to "paused"
		return my joined({statusText, movedCount as text, skippedCount as text, my cleanField(errText) & " (code " & errNumber & ")"}, ASCII character 31)
	end try
	return my joined({"ok", movedCount as text, skippedCount as text}, ASCII character 31)
end runMassBatch

on outlookProfile()
	tell application "Microsoft Outlook"
		try
			set sourceAccount to get default account
			if (get class of sourceAccount) is not exchange account then error "The default Outlook account must be an Exchange account."
			set mailboxRoot to get root folder of sourceAccount
			set localRoot to get on my computer
			set addressText to get email address of sourceAccount
			if addressText is missing value or addressText is "" then error "Could not determine the Exchange address."
			set inboxID to get id of inbox of sourceAccount
			set skipIDs to {}
			-- Do not archive mail awaiting delivery, drafts, deleted mail, or junk.
			try
				set end of skipIDs to (get id of outbox of sourceAccount)
			end try
			try
				set end of skipIDs to (get id of drafts of sourceAccount)
			end try
			try
				set end of skipIDs to (get id of deleted items of sourceAccount)
			end try
			try
				set end of skipIDs to (get id of junk mail of sourceAccount)
			end try
			return {serverRoot:mailboxRoot, serverRootID:(get id of mailboxRoot), localRootID:(get id of localRoot), ¬
				mailboxAddress:addressText, defaultInboxID:inboxID, excludedIDs:skipIDs}
		on error errText number errNumber
			error ("Check that classic Outlook is active and Exchange is the default account. " & errText) number errNumber
		end try
	end tell
end outlookProfile

on folderChildren(parentFolder)
	with timeout of 600 seconds
		tell application "Microsoft Outlook" to return (get every mail folder of parentFolder)
	end timeout
end folderChildren

on folderIdentity(mailFolder)
	tell application "Microsoft Outlook" to return {get id of mailFolder, get name of mailFolder}
end folderIdentity

on directMessageCount(mailFolder)
	tell application "Microsoft Outlook" to return (count of messages of mailFolder)
end directMessageCount

on listBranches(parentFolder, parentKey, parentLabel, skipIDs, rows)
	repeat with folderRef in my folderChildren(parentFolder)
		set {folderID, folderName} to my folderIdentity(contents of folderRef)
		if folderID is not in skipIDs then
			set pathKey to folderID as text
			set pathLabel to my cleanField(folderName)
			if parentKey is not "" then
				set pathKey to parentKey & ":" & pathKey
				set pathLabel to parentLabel & " → " & pathLabel
			end if
			set end of rows to pathKey & (ASCII character 31) & pathLabel & (ASCII character 31) & my directMessageCount(contents of folderRef)
			my listBranches(contents of folderRef, pathKey, pathLabel, skipIDs, rows)
		end if
	end repeat
end listBranches

on resolveBranch(profileData, routeText)
	if routeText is "" then set routeText to (defaultInboxID of profileData) as text
	set currentFolder to serverRoot of profileData
	set nameParts to {}
	repeat with rawID in my splitOn(routeText, ":")
		set wantedID to (contents of rawID) as integer
		if (wantedID as text) is not (contents of rawID) then error "Invalid Exchange folder path."
		if wantedID is in (excludedIDs of profileData) then error "This system folder is excluded from archiving."
		set nextFolder to missing value
		repeat with folderRef in my folderChildren(currentFolder)
			set {folderID, folderName} to my folderIdentity(contents of folderRef)
			if folderID is wantedID then
				set nextFolder to contents of folderRef
				set end of nameParts to folderName
				exit repeat
			end if
		end repeat
		if nextFolder is missing value then error "The Exchange branch no longer exists at the selected path. Select the folder again."
		set currentFolder to nextFolder
	end repeat
	return {branchFolder:currentFolder, branchRoute:routeText, branchNames:nameParts}
end resolveBranch

on oldMessageRows(sourceFolder, cutoffDate, routeText, jobIndex)
	set dateRows to {}
	set rowEnd to tab & routeText & tab & jobIndex
	with timeout of 600 seconds
	tell application "Microsoft Outlook"
		set receivedIDs to get id of every incoming message of sourceFolder whose time received < cutoffDate
		set sentIDs to get id of every outgoing message of sourceFolder whose time sent < cutoffDate
		repeat with idRef in receivedIDs
			set msgID to contents of idRef
			set msgDate to get time received of incoming message id msgID of sourceFolder
			set end of dateRows to my dateSortRow(msgDate, cutoffDate, msgID, "0", rowEnd)
		end repeat
		repeat with idRef in sentIDs
			set msgID to contents of idRef
			set msgDate to get time sent of outgoing message id msgID of sourceFolder
			set end of dateRows to my dateSortRow(msgDate, cutoffDate, msgID, "1", rowEnd)
		end repeat
	end tell
	end timeout
	return dateRows
end oldMessageRows

on dateSortRow(msgDate, cutoffDate, msgID, sentKey, rowEnd)
	if msgDate is missing value or msgDate ≥ cutoffDate then error "The message list changed. Refresh the preview."
	return ((msgDate - cutoffDate) as text) & tab & msgID & tab & sentKey & rowEnd
end dateSortRow

on scanBranch(folderRef, routeText, nameParts, cutoffDate, skipIDs, scanData)
	set jobIndex to (matchingFolders of scanData) + 1
	set dateRows to my oldMessageRows(folderRef, cutoffDate, routeText, jobIndex)
	set matchCount to count of dateRows
	if matchCount > 0 then
		set matchTotal of scanData to (matchTotal of scanData) + matchCount
		set matchingFolders of scanData to jobIndex
		set end of (jobs of scanData) to {jobRoute:routeText, jobNames:nameParts}
		set end of (sortGroups of scanData) to my joined(dateRows, linefeed)
	end if
	repeat with childRef in my folderChildren(folderRef)
		set {childID, childName} to my folderIdentity(contents of childRef)
		if childID is not in skipIDs then
			my scanBranch(contents of childRef, routeText & ":" & childID, nameParts & {childName}, cutoffDate, skipIDs, scanData)
		end if
	end repeat
end scanBranch

on explicitRoutes(routeText, inboxID)
	if routeText is "" then return {inboxID as text}
	set distinctRoutes to {}
	repeat with routeRef in my splitOn(routeText, ",")
		set routeKey to contents of routeRef
		if routeKey is "" then error "Invalid Exchange folder list."
		if routeKey is not in distinctRoutes then set end of distinctRoutes to routeKey
	end repeat
	return distinctRoutes
end explicitRoutes

on selectedRoots(distinctRoutes)
	set rootRoutes to {}
	repeat with routeRef in distinctRoutes
		set routeKey to contents of routeRef
		set covered to false
		repeat with otherRef in distinctRoutes
			if routeKey starts with ((contents of otherRef) & ":") then
				set covered to true
				exit repeat
			end if
		end repeat
		if not covered then set end of rootRoutes to routeKey
	end repeat
	return rootRoutes
end selectedRoots

on preparePlan(cutoffDate, limitValue, selectedRoutes)
	set profileData to my outlookProfile()
	set individualRoutes to my explicitRoutes(selectedRoutes, defaultInboxID of profileData)
	set branchList to {}
	set scanData to {matchTotal:0, matchingFolders:0, jobs:{}, sortGroups:{}}
	repeat with routeRef in my selectedRoots(individualRoutes)
		set branchData to my resolveBranch(profileData, contents of routeRef)
		set end of branchList to branchData
		my scanBranch(branchFolder of branchData, branchRoute of branchData, branchNames of branchData, cutoffDate, excludedIDs of profileData, scanData)
	end repeat
	set sortedRows to {}
	if (matchTotal of scanData) > 0 then
		set sortedRows to paragraphs of my planFileResult(my joined(sortGroups of scanData, linefeed), "LC_ALL=C /usr/bin/sort -n")
	end if
	set batchCount to count of sortedRows
	if batchCount is not (matchTotal of scanData) then error "Could not sort messages. Refresh the preview."
	if limitValue > 0 and batchCount > limitValue then set sortedRows to items 1 thru limitValue of sortedRows
	return {profileInfo:profileData, cutoffValue:cutoffDate, branchInfo:branchList, scanInfo:scanData, orderedRows:sortedRows, quotaRoutes:individualRoutes}
end preparePlan

on decodeOrderRow(sortRow)
	set fieldsList to my splitOn(sortRow, tab)
	return {messageKey:(item 2 of fieldsList) as integer, sentFlag:(item 3 of fieldsList is "1"), jobIndex:(item 5 of fieldsList) as integer}
end decodeOrderRow

on folderAssignments(planData)
	set routes to quotaRoutes of planData
	set assignment to {}
	repeat with jobData in jobs of scanInfo of planData
		set actualRoute to jobRoute of jobData
		set winner to 0
		set bestLength to 0
		repeat with routeIndex from 1 to count of routes
			set chosenRoute to item routeIndex of routes
			if actualRoute is chosenRoute or actualRoute starts with (chosenRoute & ":") then
				if (length of chosenRoute) > bestLength then
					set winner to routeIndex as integer
					set bestLength to length of chosenRoute
				end if
			end if
		end repeat
		if winner is 0 then error "Could not determine the message's folder branch."
		set end of assignment to winner
	end repeat
	return assignment
end folderAssignments

on matchedByFolder(planData)
	set assignment to my folderAssignments(planData)
	set totals to {}
	repeat with routeRef in quotaRoutes of planData
		set end of totals to 0
	end repeat
	repeat with sortRow in orderedRows of planData
		set bucket to item (jobIndex of my decodeOrderRow(contents of sortRow)) of assignment
		set item bucket of totals to (item bucket of totals) + 1
	end repeat
	return totals
end matchedByFolder

on limitFolderRows(planData, settingText)
	set settingParts to my splitOn(settingText, ",")
	if (count of settingParts) is not (count of quotaRoutes of planData) then error "The limits do not match the selected folders."
	set remaining to {}
	repeat with limitRef in settingParts
		set valueText to contents of limitRef
		if valueText is "all" then
			set end of remaining to -1
		else
			set end of remaining to my checkedNumber(valueText, 2147483647)
		end if
	end repeat
	set assignment to my folderAssignments(planData)
	set keptRows to {}
	repeat with sortRow in orderedRows of planData
		set bucket to item (jobIndex of my decodeOrderRow(contents of sortRow)) of assignment
		set quota to item bucket of remaining
		if quota is not 0 then
			set end of keptRows to contents of sortRow
			if quota > 0 then set item bucket of remaining to quota - 1
		end if
	end repeat
	return keptRows
end limitFolderRows

on archivePrefix(profileData)
	return {archiveFolderName, mailboxAddress of profileData}
end archivePrefix

on previewText(planData)
	set profileData to profileInfo of planData
	set branchList to branchInfo of planData
	set scanData to scanInfo of planData
	set sourcePaths to {}
	set archiveParts to {localLabel} & my archivePrefix(profileData)
	repeat with branchData in branchList
		set end of sourcePaths to my readablePath(branchNames of branchData)
	end repeat
	if (count of branchList) is 1 then set archiveParts to archiveParts & (branchNames of item 1 of branchList)
	set targetLabel to my readablePath(archiveParts)
	set sortedRows to orderedRows of planData
	set folderCount to matchingFolders of scanData
	if (count of sortedRows) < (matchTotal of scanData) then
		set visited to {}
		repeat with sortRow in sortedRows
			set folderIndex to jobIndex of my decodeOrderRow(contents of sortRow)
			if folderIndex is not in visited then set end of visited to folderIndex
		end repeat
		set folderCount to count of visited
	end if
	return my joined({my planToken(planData), my cleanField(mailboxAddress of profileData), my joined(sourcePaths, linefeed), targetLabel, ¬
		date string of (cutoffValue of planData), (matchTotal of scanData) as text, (matchingFolders of scanData) as text, ¬
		(count of sortedRows) as text, folderCount as text, my joined(my matchedByFolder(planData), ",")}, ASCII character 31)
end previewText

on planToken(planData)
	-- Hash the ordered IDs plus full paths, rather than putting mail metadata on the command line.
	set profileData to profileInfo of planData
	set scanData to scanInfo of planData
	set cutoffDate to cutoffValue of planData
	set tokenParts to {(serverRootID of profileData) as text, (localRootID of profileData) as text, mailboxAddress of profileData, ¬
		(cutoffDate as text), (matchTotal of scanData) as text, (matchingFolders of scanData) as text}
	set end of tokenParts to my joined(quotaRoutes of planData, ",")
	set end of tokenParts to (count of branchInfo of planData) as text
	repeat with branchData in branchInfo of planData
		set end of tokenParts to branchRoute of branchData
		set end of tokenParts to (count of branchNames of branchData) as text
		set tokenParts to tokenParts & (branchNames of branchData)
	end repeat
	set end of tokenParts to (count of jobs of scanData) as text
	set canonicalJobs to {}
	repeat with jobData in jobs of scanData
		set jobParts to {(jobRoute of jobData), ((count of jobNames of jobData) as text)} & (jobNames of jobData)
		-- Sort by stable Exchange route, not Outlook's enumeration order.
		-- Hex-encoding the UTF-8 names is unnecessary: length-prefix them and
		-- escape line delimiters so the sort still sees one line per job.
		set encodedJob to my encodeTokenParts(jobParts)
		set escapedJob to my joined(my splitOn(encodedJob, "\\"), "\\\\")
		set escapedJob to my joined(my splitOn(escapedJob, return), "\\r")
		set escapedJob to my joined(my splitOn(escapedJob, linefeed), "\\n")
		set end of canonicalJobs to escapedJob
	end repeat
	set sortedJobs to ""
	if canonicalJobs is not {} then set sortedJobs to my planFileResult(my joined(canonicalJobs, linefeed), "LC_ALL=C /usr/bin/sort")
	set end of tokenParts to sortedJobs
	-- Each sorted message row already includes its stable route. The final
	-- tab-separated cell is only the transient index into the current job array.
	set stableRows to ""
	if (orderedRows of planData) is not {} then ¬
		set stableRows to my planFileResult(my joined(orderedRows of planData, linefeed), "LC_ALL=C /usr/bin/sed 's/[[:blank:]][^[:blank:]]*$//'")
	set end of tokenParts to stableRows
	return word 1 of my planFileResult(my encodeTokenParts(tokenParts), "/usr/bin/shasum -a 256")
end planToken

on encodeTokenParts(tokenParts)
	set encodedParts to {}
	repeat with tokenPart in tokenParts
		set partText to contents of tokenPart
		set end of encodedParts to ((length of partText) as text) & ":" & partText
	end repeat
	return my joined(encodedParts, "")
end encodeTokenParts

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

on requestedLimit(valueText)
	if valueText is "all" then return 0
	return my checkedNumber(valueText, 2147483647)
end requestedLimit

on inspectPlan(planData, readingIndex)
	set profileData to profileInfo of planData
	set folderJobs to jobs of scanInfo of planData
	set sortedRows to orderedRows of planData
	set batchCount to count of sortedRows
	if readingIndex > batchCount then error "The message is not in this batch."
	set firstIndex to 1
	set lastIndex to batchCount
	if readingIndex > 0 then
		set firstIndex to readingIndex
		set lastIndex to readingIndex
	end if
	set rows to {}
	set contexts to my emptyContexts(folderJobs)
	repeat with msgIndex from firstIndex to lastIndex
		set messageData to my decodeOrderRow(item msgIndex of sortedRows)
		set folderIndex to jobIndex of messageData
		set contextData to my sourceContext(profileData, folderJobs, folderIndex, contexts)
		set rowText to my inspectStructuredMessage(sourceRef of contextData, sourceID of contextData, sourcePath of contextData, messageData, readingIndex > 0)
		if readingIndex > 0 then return rowText
		set end of rows to rowText
	end repeat
	return my joined(rows, ASCII character 30)
end inspectPlan

on emptyContexts(folderJobs)
	set contexts to {}
	repeat with jobData in folderJobs
		set end of contexts to missing value
	end repeat
	return contexts
end emptyContexts

on sourceContext(profileData, folderJobs, folderIndex, contexts)
	set contextData to item folderIndex of contexts
	if contextData is not missing value then return contextData
	set jobData to item folderIndex of folderJobs
	set branchData to my resolveBranch(profileData, jobRoute of jobData)
	considering case
		if (branchNames of branchData) is not (jobNames of jobData) then error "The source branch changed. Refresh the preview."
	end considering
	set sourceFolder to branchFolder of branchData
	set {expectedFolder, ignoredName} to my folderIdentity(sourceFolder)
	set contextData to {sourceRef:sourceFolder, sourceID:expectedFolder, sourcePath:my readablePath(jobNames of jobData), targetRef:missing value}
	set item folderIndex of contexts to contextData
	return contextData
end sourceContext

on inspectStructuredMessage(sourceFolder, expectedFolder, sourcePath, messageData, bodyOnly)
	set msgID to messageKey of messageData
	set isSent to sentFlag of messageData
	tell application "Microsoft Outlook"
		if isSent then
			set currentMessage to outgoing message id msgID of sourceFolder
		else
			set currentMessage to incoming message id msgID of sourceFolder
		end if
		if not (exists currentMessage) then error "The message was not found. Refresh the preview."
		if (get id of folder of currentMessage) is not expectedFolder then error "The message moved. Refresh the preview."
		if bodyOnly then
			set bodyText to get plain text content of currentMessage
			if bodyText is missing value then return ""
			return bodyText
		end if
		if isSent then
			set msgDate to get time sent of currentMessage
		else
			set msgDate to get time received of currentMessage
		end if
		set authorText to ""
		try
			set authorText to get address of sender of currentMessage
		end try
		return my joined({my cleanField(get subject of currentMessage), my cleanField(authorText), ¬
			my cleanField(msgDate as text), sourcePath}, ASCII character 31)
	end tell
end inspectStructuredMessage

on currentLocalRoot()
	tell application "Microsoft Outlook" to return (get on my computer)
end currentLocalRoot

on existingLocalChild(parentFolder, wantedName)
	tell application "Microsoft Outlook"
		set options to get every mail folder of parentFolder whose name is wantedName
		if (count of options) > 1 then error ("More than one local folder named “" & wantedName & "”.")
		if options is {} then return missing value
		set childFolder to item 1 of options
		set actualName to get name of childFolder
		considering case
			if actualName is not wantedName then error ("The local folder name “" & actualName & "” conflicts with “" & wantedName & "”.")
		end considering
		return childFolder
	end tell
end existingLocalChild

on createLocalChild(parentFolder, wantedName)
	tell application "Microsoft Outlook" to make new mail folder at parentFolder with properties {name:wantedName}
end createLocalChild

on ensureLocalPath(expectedRootID, nameParts, parentState)
	set parentFolder to my currentLocalRoot()
	set {rootID, ignoredName} to my folderIdentity(parentFolder)
	if rootID is not expectedRootID then error "The Outlook local root changed. Refresh the preview."
	repeat with nameRef in nameParts
		set wantedName to contents of nameRef
		set childFolder to my existingLocalChild(parentFolder, wantedName)
		if childFolder is missing value then
			my createLocalChild(parentFolder, wantedName)
			set childFolder to my existingLocalChild(parentFolder, wantedName)
			if childFolder is missing value then error ("Outlook could not create folder “" & wantedName & "” in the archive tree.")
			set createdCount of parentState to (createdCount of parentState) + 1
		end if
		set parentFolder to childFolder
	end repeat
	return parentFolder
end ensureLocalPath

on moveOne(sourceFolder, sourceID, targetFolder, cutoffDate, messageData)
	return my moveTracked(sourceFolder, sourceID, targetFolder, cutoffDate, messageData, {issued:false})
end moveOne

on moveTracked(sourceFolder, sourceID, targetFolder, cutoffDate, messageData, moveStatus)
	set msgID to messageKey of messageData
	set isSent to sentFlag of messageData
	with timeout of 600 seconds
	tell application "Microsoft Outlook"
		if isSent then
			set currentMessage to outgoing message id msgID of sourceFolder
		else
			set currentMessage to incoming message id msgID of sourceFolder
		end if
		if not (exists currentMessage) then return false
		if (get id of folder of currentMessage) is not sourceID then return false
		if isSent then
			set messageDate to get time sent of currentMessage
		else
			set messageDate to get time received of currentMessage
		end if
		if messageDate is missing value then return false
		if messageDate ≥ cutoffDate then return false
		set issued of moveStatus to true
		move currentMessage to targetFolder
	end tell
	end timeout
	return true
end moveTracked

on applyPlan(planData, transferLimit)
	set profileData to profileInfo of planData
	set folderJobs to jobs of scanInfo of planData
	set sortedRows to orderedRows of planData
	set contexts to my emptyContexts(folderJobs)
	set localState to {createdCount:0}
	set movedCount to 0
	set skippedCount to 0
	try
		repeat with sortRow in sortedRows
			if transferLimit > 0 and (movedCount + skippedCount) ≥ transferLimit then exit repeat
			set messageData to my decodeOrderRow(contents of sortRow)
			set folderIndex to jobIndex of messageData
			set contextData to my sourceContext(profileData, folderJobs, folderIndex, contexts)
			set targetFolder to targetRef of contextData
			if targetFolder is missing value then
				set targetFolder to my ensureLocalPath(localRootID of profileData, my archivePrefix(profileData) & jobNames of item folderIndex of folderJobs, localState)
				set {targetID, ignoredName} to my folderIdentity(targetFolder)
				if targetID is (sourceID of contextData) or targetID is (localRootID of profileData) then error "Invalid destination folder."
				set targetRef of contextData to targetFolder
				set item folderIndex of contexts to contextData
			end if
			if my moveOne(sourceRef of contextData, sourceID of contextData, targetFolder, cutoffValue of planData, messageData) then
				set movedCount to movedCount + 1
			else
				set skippedCount to skippedCount + 1
			end if
		end repeat
	on error errText number errNumber
		if errNumber is -1712 then ¬
			error ("Outlook timed out during transfer. Confirmed moves: " & movedCount & ". Skipped: " & skippedCount & ¬
				". The last command may have completed without confirmation. Wait for Outlook, check the source folders and the local archive, then refresh the preview.") number errNumber
		error ("Transfer stopped. Messages accepted by Outlook: " & movedCount & ". Folders created: " & ¬
			(createdCount of localState) & ". Check the local archive before retrying. " & errText) number errNumber
	end try
	return "Messages accepted by Outlook: " & movedCount & ". Skipped: " & skippedCount & ¬
		". Folders created: " & (createdCount of localState) & "." & linefeed & "Check messages and attachments in Structured Archive."
end applyPlan

on checkedNumber(rawValue, maximumValue)
	if rawValue is "" then error "Enter a positive whole number."
	repeat with digitRef in characters of rawValue
		if "0123456789" does not contain (contents of digitRef) then error "Enter a positive whole number."
	end repeat
	set numberValue to rawValue as integer
	if numberValue < 1 or numberValue > maximumValue then error ("Expected a value from 1 to " & maximumValue & ".")
	return numberValue
end checkedNumber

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
		set dateParts to my splitOn(dateText, "-")
	else
		set ageDays to my checkedNumber(filterText, 36500)
		set dateParts to words of (do shell script ("/bin/date -v-" & ageDays & "d '+%Y %m %d'"))
	end if
	set cutoffDate to current date
	set time of cutoffDate to 43200
	set day of cutoffDate to 1
	set year of cutoffDate to (item 1 of dateParts as integer)
	set month of cutoffDate to (item 2 of dateParts as integer)
	set day of cutoffDate to (item 3 of dateParts as integer)
	set time of cutoffDate to 0
	return cutoffDate
end cutoffForFilter

on joined(textValues, separatorValue)
	set oldDelimiters to AppleScript's text item delimiters
	set AppleScript's text item delimiters to separatorValue
	set outputText to textValues as text
	set AppleScript's text item delimiters to oldDelimiters
	return outputText
end joined

on splitOn(inputText, separatorValue)
	set oldDelimiters to AppleScript's text item delimiters
	set AppleScript's text item delimiters to separatorValue
	set outputParts to text items of inputText
	set AppleScript's text item delimiters to oldDelimiters
	return outputParts
end splitOn

on cleanField(inputText)
	return my joined(my splitOn(inputText, {ASCII character 30, ASCII character 31, return, linefeed}), " ")
end cleanField

on readablePath(pathParts)
	return my cleanField(my joined(pathParts, " → "))
end readablePath
