-- Called only for a uniquely named, private copy created by inspect_pptx.py.
on run argv
    set sourceFile to POSIX file (item 1 of argv) as alias
    set pdfFile to POSIX file (item 2 of argv)
    set docName to item 3 of argv
    set expectedCount to (item 4 of argv) as integer
    if docName does not start with "typeset-preview-" then error "Expected private staging copy"
    tell application "Microsoft PowerPoint"
        if exists presentation docName then error "Staging copy already open"
        set owned to false
        try
            with timeout of 90 seconds
                open sourceFile
                repeat 150 times
                    if exists presentation docName then
                        set targetDoc to presentation docName
                        set actualPath to full name of targetDoc
                        if actualPath is not (item 1 of argv) and ("/private" & actualPath) is not (item 1 of argv) and actualPath is not (sourceFile as text) then error ("Unexpected document path " & actualPath)
                        set owned to true
                        if (count slides of targetDoc) is expectedCount then exit repeat
                    end if
                    delay 0.2
                end repeat
                if not owned then error "Timed out opening temporary deck"
                if (count slides of targetDoc) is not expectedCount then error "Incomplete presentation"
                save targetDoc in pdfFile as save as PDF
            end timeout
        on error msg number errNum
            if owned then
                try
                    close presentation docName saving no
                end try
            end if
            error msg number errNum
        end try
        if owned and (exists presentation docName) then close presentation docName saving no
    end tell
end run
