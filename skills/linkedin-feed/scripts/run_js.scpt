on run argv
  set jsFile to item 1 of argv
  set wid to (item 2 of argv) as integer
  set js to read POSIX file jsFile as «class utf8»
  tell application "Google Chrome"
    set w to first window whose id is wid
    return execute last tab of w javascript js
  end tell
end run
