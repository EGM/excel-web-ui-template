# excel-web-ui-template

A template for Excel macro-enabled workbooks that want to use HTML windows
instead of forms. The VBA libraries come from reTARDIS (`retardis-schedule-generator`).

## The pieces

- **`WebUITemplate.xlsm`** – the workbook. The VBA code in
  `src/` owns the web window and the host calls.
- **`src/`** – all VBA source. Every VBA file in `src/` goes into the
  workbook.
  - **Stock libraries** (from reTARDIS, leave as they are):
    `stdICallable.cls`, `stdJSON.cls`, `stdWebView.cls`, `stdWindow.cls`.
    `stdWebView` hosts WebView2, `stdWindow` creates the top-level window,
    `stdJSON` reads and writes JSON, `stdICallable` is an interface used by
    both.
  - **Your code**: `WebHost.cls` (opens a WebView2 window, maps `dist/` onto
    the virtual host `app.local`, and exposes itself to the page as the host
    object `host`) and `WebHostMacros.bas` (`ShowWebUI`, `CloseWebUI`).
- **`dist/`** – the web page. `dist/index.html` is a small demo: it reads and
  writes a note in `Home!B1` through `host.Request(...)`.
- **`build-vba.ps1`** – builds the VBA project from `src/` into the workbook,
  compiles it, and runs a small test macro.

## The host object

The page reaches Excel through `window.chrome.webview.hostObjects.host`:

- `Request(jsonString) As String` – one JSON request in, one JSON envelope out
  (`{"ok":true,...}` or `{"ok":false,"error":"..."}`). Add your actions in the
  `Select Case` in `WebHost.cls`. The demo actions are `hello`, `getNote` and
  `setNote` (reads and writes `Home!B1`).
- `Ping() As String` – returns `pong`.
- `SyncSize()` – fits the page to the window. The demo page polls it.
- `Toast(message)` – writes a message to the element with id `toast`.

## Build

Close Excel first. Excel must allow access to the VBA project:
File > Options > Trust Center > Trust Center Settings > Macro Settings >
Trust access to the VBA project object model.

    powershell.exe -NoProfile -ExecutionPolicy Bypass -File build-vba.ps1
    powershell.exe -NoProfile -ExecutionPolicy Bypass -File build-vba.ps1 -DryRun

To add a module, put its file in `src/`. To remove a module, delete its file
from `src/` and run the build again.
