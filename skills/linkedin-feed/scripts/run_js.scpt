on run argv
  set jsFile to item 1 of argv
  set wid to (item 2 of argv) as integer
  set js to read POSIX file jsFile as «class utf8»
  tell application "Google Chrome"
    set w to first window whose id is wid
    repeat with t in tabs of w
      if (URL of t) starts with "https://www.linkedin.com/feed" then return execute t javascript js
    end repeat
    error "no LinkedIn feed tab in this window"
  end tell
end run
