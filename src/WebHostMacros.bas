Attribute VB_Name = "WebHostMacros"
Option Explicit

'@Folder("WebUI")
' Macros that open and close the web window. Run them from the Macros dialog or
' call them from a ribbon callback. Both use the predeclared WebHost instance,
' so CloseWebUI closes the window that ShowWebUI opened.

Public Sub ShowWebUI()
    WebHost.Show
End Sub

Public Sub CloseWebUI()
    WebHost.CloseIt
End Sub
