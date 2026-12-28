on run argv
  set wid to (item 1 of argv) as integer
  tell application "Google Chrome"
    set w to first window whose id is wid
    set index of w to 1
    try
      set miniaturized of w to false
    end try
    activate
  end tell
  return "raised"
end run
