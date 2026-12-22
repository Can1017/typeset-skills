on run argv
    set pptxPath to item 1 of argv
    set pdfPath to item 2 of argv
    set pptxFile to POSIX file pptxPath
    set pdfFile to POSIX file pdfPath
    tell application "Microsoft PowerPoint"
        open pptxFile
        delay 2
        save active presentation in pdfFile as save as PDF
        close active presentation saving no
    end tell
end run
