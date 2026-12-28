on run argv
  set u to item 1 of argv
  tell application "Google Chrome"
    set targetWin to missing value
    repeat with w in windows
      repeat with t in tabs of w
        if (URL of t) starts with "https://mail.google.com" then
          set targetWin to w
          exit repeat
        end if
      end repeat
      if targetWin is not missing value then exit repeat
    end repeat
    if targetWin is missing value then
      -- fallback: front window
      set targetWin to front window
    end if
    tell targetWin
      make new tab with properties {URL:u}
    end tell
    return id of targetWin
  end tell
end run
