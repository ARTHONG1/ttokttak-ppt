on run argv
    set sourceFile to (POSIX file (item 1 of argv)) as alias
    set pdfPath to (POSIX file (item 2 of argv)) as text
    set uniqueName to item 3 of argv
    with timeout of 150 seconds
        tell application "Microsoft PowerPoint"
            open sourceFile
            repeat 100 times
                if exists presentation uniqueName then exit repeat
                delay 0.1
            end repeat
            if not (exists presentation uniqueName) then error "Cannot identify temporary presentation"
            set targetDeck to presentation uniqueName
            try
                save targetDeck in pdfPath as save as PDF
            on error msg number num
                try
                    close presentation uniqueName saving no
                end try
                error msg number num
            end try
            if exists presentation uniqueName then close presentation uniqueName saving no
        end tell
    end timeout
end run
