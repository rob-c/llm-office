-- AppleScript / System Events helper for driving macOS Microsoft Office windows
-- and creating/closing blank scratch documents for live llm-office testing.
--
-- Usage:
--   osascript pane.applescript <cmd> <app> [arg]
-- Commands:
--   open        <app> [window]  Activate app and click the "llm-office" Home ribbon button
--   close       <app> [window]  Close the llm-office task pane if open
--   ribbon      <app>           Check whether the ribbon is visible or collapsed
--   expand      <app>           Toggle ribbon expanded (Option-Command-R)
--   new-doc     <app>           Create a brand-new blank workbook / document / presentation
--   close-doc   <app> [title]   Close a scratch document without saving

on run argv
  if (count of argv) < 2 then error "usage: pane.applescript <cmd> <app> [arg]"
  set cmd to item 1 of argv
  set appName to my resolveApp(item 2 of argv)
  set arg3 to ""
  if (count of argv) >= 3 then set arg3 to item 3 of argv

  if cmd is "new-doc" then
    return my newBlankDoc(appName)
  else if cmd is "close-doc" then
    return my closeScratchDoc(appName, arg3)
  else if cmd is "ribbon" then
    return my ribbonState(appName)
  else if cmd is "expand" then
    return my expandRibbon(appName)
  else if cmd is "open" then
    return my openPane(appName, arg3)
  else if cmd is "open-addins" then
    return my openAddinsPopover(appName, arg3)
  else if cmd is "close" then
    return my closePane(appName, arg3)
  else
    error "unknown command: " & cmd
  end if
end run

on resolveApp(rawName)
  set lc to do shell script "printf '%s' " & quoted form of rawName & " | tr '[:upper:]' '[:lower:]'"
  if lc is "excel" or lc is "xlsx" then return "Microsoft Excel"
  if lc is "word" or lc is "docx" then return "Microsoft Word"
  if lc is "powerpoint" or lc is "ppt" or lc is "pptx" then return "Microsoft PowerPoint"
  if lc is "outlook" or lc is "mail" then return "Microsoft Outlook"
  return rawName
end resolveApp

on newBlankDoc(appName)
  if appName is "Microsoft Excel" then
    tell application "Microsoft Excel"
      activate
      set wb to make new workbook
      return name of wb
    end tell
  else if appName is "Microsoft Word" then
    tell application "Microsoft Word"
      activate
      set doc to make new document
      return name of doc
    end tell
  else if appName is "Microsoft PowerPoint" then
    tell application "Microsoft PowerPoint"
      activate
      set pres to make new presentation
      -- Add one blank Title Slide so the presentation window renders cleanly
      make new slide at end of pres with properties {layout:slide layout title slide}
      return name of pres
    end tell
  else
    error "new-doc is only supported for Excel, Word, and PowerPoint"
  end if
end newBlankDoc

on closeScratchDoc(appName, docTitle)
  if appName is "Microsoft Excel" then
    tell application "Microsoft Excel"
      if docTitle is "" then
        if (count of workbooks) > 0 then
          close active workbook saving no
          return "closed active workbook"
        end if
      else if exists workbook docTitle then
        close workbook docTitle saving no
        return "closed " & docTitle
      end if
    end tell
  else if appName is "Microsoft Word" then
    tell application "Microsoft Word"
      if docTitle is "" then
        if (count of documents) > 0 then
          close active document saving no
          return "closed active document"
        end if
      else if exists document docTitle then
        close document docTitle saving no
        return "closed " & docTitle
      end if
    end tell
  else if appName is "Microsoft PowerPoint" then
    tell application "Microsoft PowerPoint"
      repeat with i from (count of presentations) to 1 by -1
        if docTitle is "" or (name of presentation i is docTitle) then
          close presentation i saving no
          return "closed " & docTitle
        end if
      end repeat
    end tell
  end if
  return "not found: " & docTitle
end closeScratchDoc

on ribbonState(appName)
  tell application "System Events"
    if not (exists process appName) then return "not-running"
    tell process appName
      if (count of windows) is 0 then return "no-window"
      set w to front window
      try
        set hit to first button of tab group 1 of w whose description contains "llm-office" or title contains "llm-office"
        return "visible"
      on error
        return "hidden-or-missing"
      end try
    end tell
  end tell
end ribbonState

on expandRibbon(appName)
  tell application appName to activate
  delay 0.3
  tell application "System Events"
    tell process appName
      -- Select Home tab if present, then toggle ribbon with Option-Command-R if collapsed
      keystroke "r" using {option down, command down}
    end tell
  end tell
  delay 0.4
  return "toggled-ribbon"
end expandRibbon

on openPane(appName, winName)
  tell application appName to activate
  delay 0.3
  tell application "System Events"
    tell process appName
      if (count of windows) is 0 then error "no open windows in " & appName
      if winName is not "" then
        repeat with w in windows
          if name of w contains winName then
            perform action "AXRaise" of w
            exit repeat
          end if
        end repeat
      end if
      delay 0.2
      -- Ensure Home ribbon tab is selected and expanded (never click Home if already selected & expanded, which collapses the ribbon on macOS Office!)
      set w to front window
      set needHome to not (exists scroll area 1 of tab group 1 of w)
      try
        repeat with rb in (every radio button of tab group 1 of w)
          if (title of rb is "Home") or (description of rb is "Home") then
            set isSel to false
            try
              set isSel to ((value of rb) is 1)
            end try
            if needHome or (not isSel) then
              click rb
              delay 0.35
            end if
            exit repeat
          end if
        end repeat
      end try
      -- Look for the llm-office button anywhere inside tab group 1
      try
        set allElems to entire contents of tab group 1 of w
        repeat with el in allElems
          try
            set r to role of el
            if r is "AXButton" then
              set t to ""
              set d to ""
              try
                set t to title of el
              end try
              try
                set d to description of el
              end try
              if (t contains "llm-office") or (d contains "llm-office") then
                click el
                return "clicked llm-office ribbon button"
              end if
            end if
          end try
        end repeat
      end try
      error "llm-office ribbon button not found on Home tab in " & appName
    end tell
  end tell
end openPane

on openAddinsPopover(appName, winName)
  tell application appName to activate
  delay 0.25
  tell application "System Events"
    tell process appName
      if (count of windows) is 0 then error "no window open in " & appName
      set w to front window
      if winName is not "" then
        repeat with cand in windows
          if name of cand contains winName then
            perform action "AXRaise" of cand
            set w to cand
            exit repeat
          end if
        end repeat
      end if
      delay 0.2
      set needHome to not (exists scroll area 1 of tab group 1 of w)
      try
        repeat with rb in (every radio button of tab group 1 of w)
          if (title of rb is "Home") or (description of rb is "Home") then
            set isSel to false
            try
              set isSel to ((value of rb) is 1)
            end try
            if needHome or (not isSel) then
              click rb
              delay 0.35
            end if
            exit repeat
          end if
        end repeat
      end try
      repeat with g in (every group of scroll area 1 of tab group 1 of w)
        repeat with b in (every button of g)
          set t to ""
          try
            set t to (title of b as text)
          end try
          if t starts with "Add" then
            click b
            return "clicked Add-ins"
          end if
        end repeat
      end repeat
      error "Add-ins button not found on Home tab in " & appName
    end tell
  end tell
end openAddinsPopover

on closePane(appName, winName)
  tell application appName to activate
  delay 0.2
  tell application "System Events"
    tell process appName
      if (count of windows) is 0 then return "no-window"
      set w to front window
      if winName is not "" then
        repeat with cand in windows
          if name of cand contains winName then
            set w to cand
            exit repeat
          end if
        end repeat
      end if
      -- Look for Close button inside the task pane container (sibling of AXWebArea or group titled llm-office)
      try
        set allElems to entire contents of w
        repeat with el in allElems
          try
            if role of el is "AXButton" then
              set d to description of el
              set t to title of el
              if (d is "Close" or t is "Close") then
                -- Only click Close buttons belonging to a task pane group, not the document window's AXCloseButton
                set sr to ""
                try
                  set sr to subrole of el
                end try
                if sr is not "AXCloseButton" then
                  set p to value of attribute "AXParent" of el
                  set pt to ""
                  try
                    set pt to title of p
                  end try
                  if pt contains "llm-office" or pt contains "Task Pane" or pt is "" then
                    click el
                    return "closed pane"
                  end if
                end if
              end if
            end if
          end try
        end repeat
      end try
      return "pane-close-not-found"
    end tell
  end tell
end closePane
