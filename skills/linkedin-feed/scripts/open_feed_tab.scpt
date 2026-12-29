on run argv
  set u to item 1 of argv
  tell application "Google Chrome"
    -- use the front window: bring the wanted Chrome profile to the front first
    set targetWin to front window
    tell targetWin
      make new tab with properties {URL:u}
    end tell
    return id of targetWin
  end tell
end run
