-- DocPilot: export one .docx to PDF with Word for Mac.
-- argv: input docx, output pdf
on run argv
	set inPath to item 1 of argv
	set outPath to item 2 of argv
	with timeout of 600 seconds
		tell application "Microsoft Word"
			set oldAlerts to display alerts
			set display alerts to alerts none
			set d to missing value
			try
				open file name inPath without confirm conversions and add to recent files
				set d to active document
				repaginate d
				save as d file name outPath file format format PDF without add to recent files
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
end run
