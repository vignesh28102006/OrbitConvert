on run
 my launchOrbit({})
end run

on open documentsToOpen
 my launchOrbit(documentsToOpen)
end open

on launchOrbit(itemsToOpen)
 set basePath to (POSIX path of (path to application support from user domain)) & "OrbitDesktop/"
 set currentTag to do shell script "/bin/cat " & quoted form of (basePath & "current.txt")
 set core to basePath & currentTag & "/OrbitCore"
 set invocation to quoted form of core
 repeat with doc in itemsToOpen
  set invocation to invocation & " " & quoted form of (POSIX path of doc)
 end repeat
 do shell script invocation & " </dev/null >/dev/null 2>&1 &"
end launchOrbit
