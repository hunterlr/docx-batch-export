# Docx batch exporter

> Desktop tool that turns a pile of .docx files into an organised export folder.

## What it does

Public-opinion reports arrive as dozens of `.docx` files with inconsistent names. Someone has to
open each one, pull the content out, and file it under the right folder — which is twenty minutes
of dragging files and one missed file away from being wrong.

This tool does it in one pass:

- pick the `.docx` files to import (multi-select, or drop a folder's worth)
- choose the export folder
- it walks the list, extracts each document with NPOI, writes the result, and shows
  `正在导出文件 n/m` while it runs
- failures are reported per file, so one broken document does not stop the batch

## Interface

One window: a file list on the left, the selected file on the right, a progress line, and two
buttons (import / export). The screenshot in `screenshots/01-main.png` is the real window.

## Notes

- The executable is named `舆情小工具.exe` — it was written for a public-opinion monitoring
  workflow, and that name stuck.
- Nothing leaves the machine: it reads local `.docx` files and writes local output.

## Tech

WinForms on .NET Framework 4.x, built with MSBuild only — no installer, no NuGet restore.
Third-party assemblies are vendored under `lib/` so the project compiles on a machine with no
package feed:

| Assembly | Licence |
|---|---|
| Newtonsoft.Json | MIT |
| websocket-sharp | MIT |
| Interop.MSHTML | ships with the .NET Framework |

## Build

```bat
%WINDIR%\Microsoft.NET\Framework64\v4.0.30319\MSBuild.exe WindowsFormsApplication1.csproj /p:Configuration=Release
```

Output goes to `bin\Release\`. There is no installer: copy the folder and run the exe.

## Configuration

The server address is a single field in `Global.cs` and ships pointing at `127.0.0.1`. Replace it
with your own endpoint before using the client. No credentials, tokens or keys are stored in this
repository — the client authenticates at runtime and keeps nothing on disk.
