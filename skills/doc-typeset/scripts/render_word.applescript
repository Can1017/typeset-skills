-- Only address the uniquely named, staged document. Never close the active document.
on run argv
    set src to item 1 of argv
    set outputFile to POSIX file (item 2 of argv)
    set docName to item 3 of argv
    set inputFile to POSIX file src as alias
    tell application "Microsoft Word"
        with timeout of 100 seconds
            if exists document docName then error "Staging copy already open"
            open inputFile add to recent files false
            try
                set sample to document docName
                repaginate sample
                repeat with contentsTable in (get tables of contents of sample)
                    update page numbers contentsTable
                end repeat
                repaginate sample
                save as sample file name outputFile file format format PDF add to recent files false
                close sample saving no
                return version
            on error details number code
                try
                    close document docName saving no
                end try
                error details number code
            end try
        end timeout
    end tell
end run
