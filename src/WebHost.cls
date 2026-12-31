VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "WebHost"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True

Option Explicit

'@Folder("WebUI")
'@description Hosts a web page (dist/index.html) in a WebView2 window and
' exposes this class to the page as the host object `host`.
'
' WINDOW CLASS
' The host window is created with the built-in BUTTON class, not STATIC. A
' top-level STATIC window reports its entire non-client area as HTTRANSPARENT,
' so clicks on the caption buttons and the sizing border fell through to
' whatever was behind the window. A BUTTON window has a normal frame.
' BUTTON is a system class, so nothing here registers a window class, passes a
' window-procedure pointer, or installs a subclass. RegisterClassExW +
' DefWindowProcW crashed Excel with BEX64 / 0xC0000409 fail-fast in ntdll.
'
' Requires (all in src/ and in build-vba.json):
'   stdWindow.cls   - creates the host window
'   stdWebView.cls  - WebView2 host. Carries its own COM thunk machinery, so
'                     stdCOM.cls and CMonitors.cls are NOT dependencies.
'   stdJSON.cls     - request/response payloads
'   (stdLambda.cls in lib/ is only needed if you pass stdLambda callbacks to
'   OnReady.)
'
' WebView2Loader.dll needs no deployment. stdWebView declares it by bare name,
' and Windows searches the directory of the loading module first - EXCEL.EXE's
' own folder, where Office already ships WebView2Loader.dll. The Edge WebView2
' runtime provides the browser behind it.
'
' Usage
'   WebHost.Show                    ' from a macro or a ribbon callback
'   WebHost.OpenAt "page2"          ' deep-link to #/page2
'   WebHost.CloseIt

Private Const HOST_NAME As String = "app.local"
Private Const START_PAGE As String = "index.html"
Private Const APP_TITLE As String = "Web UI"

' Built-in system class: a normal frame with working caption buttons. See the
' class notes above for why this is not STATIC.
Private Const HOST_CLASS As String = "BUTTON"

' WS_VISIBLE | WS_CAPTION | WS_SYSMENU | WS_THICKFRAME | WS_MINIMIZEBOX | WS_MAXIMIZEBOX
' (overlapped base style is 0, so no WS_POPUP is needed - deliberately positive
' literals only, since &H80000000 overflows a VBA Long constant.)
Private Const APP_WINDOW_STYLE As Long = &H10000000 Or &HC00000 Or &H80000 Or &H40000 Or &H20000 Or &H10000

Private Type TRect
    Left As Long
    Top As Long
    Right As Long
    Bottom As Long
End Type

Private Declare PtrSafe Function GetClientRect Lib "user32" (ByVal hwnd As LongPtr, ByRef lpRect As TRect) As Long

Private m_Host As stdWindow
Private m_Web As stdWebView
Private m_ClientWidth As Long
Private m_ClientHeight As Long

' ---------------------------------------------------------------------------
' Lifecycle
' ---------------------------------------------------------------------------

Public Sub Show(Optional ByVal startHash As String = "")
    Dim folder As String
    Dim client As TRect

    If IsOpen Then
        BringToFront
        If Len(startHash) > 0 Then
            m_Web.JavaScriptRun "location.hash=" & QuoteJs(startHash) & ";void 0;"
        End If
        Exit Sub
    End If

    folder = AppFolder()
    If Len(folder) = 0 Then
        Err.Raise vbObjectError + 700, "WebHost", _
            "Could not find the web app. Expected a 'dist' folder next to this workbook."
    End If

    Application.StatusBar = "Starting " & APP_TITLE & "..."

    On Error GoTo Failed

    Set m_Host = stdWindow.Create(HOST_CLASS, 120, 80, 1280, 860, APP_TITLE, APP_WINDOW_STYLE)
    m_Host.Visible = True

    Set m_Web = stdWebView.CreateFromHwnd(m_Host.handle)

    ' Remember the size the controller was created at, so SyncSize only resizes
    ' the page after the user actually changes the window.
    Call GetClientRect(m_Host.handle, client)
    m_ClientWidth = client.Right - client.Left
    m_ClientHeight = client.Bottom - client.Top

    ' Map the folder before navigating, and inject the host object before the
    ' page's scripts run so the page can call Excel at once.
    m_Web.SetVirtualHostNameToFolderMapping HOST_NAME, folder
    m_Web.AddHostObject "host", Me
    m_Web.Navigate "https://" & HOST_NAME & "/" & START_PAGE & startHash

    Application.StatusBar = False
    BringToFront
    Exit Sub

Failed:
    Application.StatusBar = False
    CloseIt
    Err.Raise Err.Number, "WebHost.Show", Err.Description
End Sub

' Minimise Excel and bring the app window to the front, so Excel does not
' cover the app when the macro returns.
Private Sub BringToFront()
    On Error Resume Next
    Application.WindowState = xlMinimized
    m_Host.Activate
End Sub

' Open the app straight to a hash route.
Public Sub OpenAt(ByVal hashRoute As String)
    Show "#/" & hashRoute
End Sub

Public Sub CloseIt()
    On Error Resume Next
    Application.StatusBar = False
    If Not m_Web Is Nothing Then m_Web.Quit
    Set m_Web = Nothing
    Set m_Host = Nothing
End Sub

Public Property Get IsOpen() As Boolean
    On Error Resume Next
    IsOpen = False
    If m_Host Is Nothing Then Exit Property
    ' The caption's close button destroys the frame; treat that as closed.
    If Not m_Host.Exists Then Exit Property
    If m_Web Is Nothing Then Exit Property
    IsOpen = m_Web.IsReady
End Property

' Run JavaScript in the open page. Does nothing when the window is closed.
Public Sub RunJavaScript(ByVal script As String)
    If Not IsOpen Then Exit Sub
    On Error Resume Next
    m_Web.JavaScriptRun script
End Sub

' Show a small note in the page. The page looks for the element with id
' "toast" and writes the message there.
Public Sub Toast(ByVal message As String)
    RunJavaScript "(function(){var e=document.getElementById('toast');" & _
        "if(e){e.textContent=" & QuoteJs(message) & ";}})();"
End Sub

' Fit the WebView2 surface to the frame's current client area.
'@remark - WebView2 sizes itself once, when the controller is created, and this
' class deliberately installs no window hook, so the page calls this through the
' host object (see dist/index.html). It does nothing unless the size changed.
Public Sub SyncSize()
    Dim client As TRect
    Dim w As Long
    Dim h As Long

    On Error Resume Next

    If m_Web Is Nothing Then Exit Sub
    If m_Host Is Nothing Then Exit Sub
    If Not m_Host.Exists Then Exit Sub

    Call GetClientRect(m_Host.handle, client)
    w = client.Right - client.Left
    h = client.Bottom - client.Top

    ' Minimised or not laid out yet - nothing sensible to fit to.
    If w <= 0 Or h <= 0 Then Exit Sub
    If w = m_ClientWidth And h = m_ClientHeight Then Exit Sub

    m_ClientWidth = w
    m_ClientHeight = h
    m_Web.Resize
End Sub

' ---------------------------------------------------------------------------
' Host object surface called by the page (window.chrome.webview.hostObjects.host)
' ---------------------------------------------------------------------------

' Single entry point for the page: a JSON request in, a JSON envelope out.
' Add your own actions in the Select Case below.
Public Function Request(ByVal requestJson As String) As String
    Dim envelope As stdJSON
    Dim req As stdJSON
    Dim action As String

    On Error GoTo Failed

    Set req = stdJSON.CreateFromString(requestJson)
    If req.Exists("action") Then action = CStr(req("action"))

    Set envelope = stdJSON.Create()
    Select Case action
        Case "hello"
            envelope.Add "ok", True
            envelope.Add "message", "Hello from Excel " & Application.Version & "."
        Case "getNote"
            envelope.Add "ok", True
            envelope.Add "value", CStr(NoteCell().Value)
        Case "setNote"
            NoteCell().Value = CStr(req("text"))
            envelope.Add "ok", True
            envelope.Add "value", CStr(NoteCell().Value)
        Case Else
            envelope.Add "ok", False
            envelope.Add "error", "Unknown action: " & action
    End Select
    Request = envelope.ToString()
    Exit Function

Failed:
    Set envelope = stdJSON.Create()
    envelope.Add "ok", False
    envelope.Add "error", Err.Description
    Request = envelope.ToString()
End Function

' Cheap connectivity probe for troubleshooting.
Public Function Ping() As String
    Ping = "pong"
End Function

' The demo note lives in cell B1 of the Home sheet. Change the sheet or cell
' here to store the note somewhere else.
Private Function NoteCell() As Range
    Set NoteCell = ThisWorkbook.Worksheets("Home").Range("B1")
End Function

' ---------------------------------------------------------------------------
' Helpers
' ---------------------------------------------------------------------------

' Quote a value as a JavaScript (and therefore JSON) string literal.
Private Function QuoteJs(ByVal s As String) As String
    Dim out As String
    out = Replace(s, "\", "\\")
    out = Replace(out, """", "\""")
    out = Replace(out, vbCr, "\r")
    out = Replace(out, vbLf, "\n")
    out = Replace(out, vbTab, "\t")
    QuoteJs = """" & out & """"
End Function

Private Function AppFolder() As String
    Dim basePath As String
    Dim candidate As String

    basePath = ThisWorkbook.Path
    If Len(basePath) = 0 Then Exit Function

    candidate = basePath & Application.PathSeparator & "dist"
    If Len(Dir$(candidate & Application.PathSeparator & START_PAGE)) > 0 Then
        AppFolder = candidate
    End If
End Function
