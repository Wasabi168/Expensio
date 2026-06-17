Set oWS = CreateObject("WScript.Shell")
linkPath = oWS.SpecialFolders("Desktop") & "\Expensio NAS Deploy.lnk"
Set oLink = oWS.CreateShortcut(linkPath)
oLink.TargetPath = WScript.Arguments(0)
oLink.WorkingDirectory = WScript.Arguments(1)
oLink.Description = "Deploy Expensio to NAS"
oLink.Save
