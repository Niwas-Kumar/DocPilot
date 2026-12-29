-- DocPilot: page number of each bookmark whose name starts with argv 2.
-- argv: input docx, bookmark prefix, "" or PDF to export in the same session
-- prints: total<TAB>n, then name<TAB>page per line
on run argv
	set inPath to item 1 of argv
	set pre to item 2 of argv
	set outPath to item 3 of argv
	set out to ""
	with timeout of 900 seconds
		tell application "Microsoft Word"
			set oldAlerts to display alerts
			set display alerts to alerts none
			set d to missing value
			try
				open file name inPath without confirm conversions and add to recent files
				set d to active document
				repaginate d
				set out to "total" & tab & (compute statistics d statistic statistic pages) & linefeed
				repeat with b in (get bookmarks of d)
					set nm to name of b
					if nm starts with pre then
						set pg to get range information (text object of b) information type active end page number
						set out to out & nm & tab & pg & linefeed
					end if
				end repeat
				if outPath is not "" then save as d file name outPath file format format PDF without add to recent files
				close d saving no
				set display alerts to oldAlerts
			on error msg number n
				try
					if d is not missing value then close d saving no
				end try
				set display alerts to oldAlerts
				error msg number n
			end try
		end tell
	end timeout
	return out
end run
