# Document.Viewer (C++17 / Qt6 port)

This is a C++17 / Qt6 port of the original VB.NET/WPF Document.Viewer, located alongside the legacy project in `cpp-qt6/`.

## What it is

A document viewer that opens `.txt`, `.html/.htm`, `.rtf`, `.xaml`, `.docx`, and `.xps` files, with a menu-bar/toolbar UI (the Qt equivalent of the original Fluent.Ribbon), recent documents, print, text export, zoom, text-to-speech, themes, and an About/Options dialog.

## Build requirements

- CMake ≥ 3.16
- Qt 6 (Core, Gui, Widgets, PrintSupport, TextToSpeech)
- zlib (used for best-effort `.docx`/`.xps` text extraction)

On Debian/Ubuntu: `qt6-base-dev`, `qt6-printsupport-dev`, `qt6-texttospeech-dev`, `zlib1g-dev`.

## Build

```bash
cd cpp-qt6
cmake -S . -B build -DCMAKE_BUILD_TYPE=Release
cmake --build build -j
```

The executable is produced at `build/Document.Viewer`.

## Usage

```bash
./build/Document.Viewer [file1 file2 ...]
```

## Format support notes

| Format | Handling |
|--------|----------|
| `.txt` | Native plain text |
| `.html/.htm` | Native HTML rendering (`QTextEdit::setHtml`) |
| `.rtf` | Best-effort RTF → text stripping |
| `.xaml` | XML tags stripped, shown as readable text |
| `.docx` | ZIP (OPC) extracted via zlib; `word/document.xml` stripped to text |
| `.xps` | ZIP (OPC) extracted via zlib; XML parts stripped to text |

`.docx`/`.xps` are ZIP-based, so full fidelity rendering isn't possible without a dedicated layout engine; the port extracts readable text, matching the original's "best effort / TODO" spirit for those formats.

## Files

- `CMakeLists.txt` — build
- `main.cpp` — entry point
- `Settings.{hpp,cpp}` — user settings via QSettings (replaces `My.Settings`)
- `MainWindow.{hpp,cpp}` — main window, menus, toolbar, recent docs, print/export/speech
- `DocumentWidget.{hpp,cpp}` — central document view with format dispatch
- `AboutDialog.{hpp,cpp}` — About box
- `OptionsDialog.{hpp,cpp}` — theme options
- `resources.qrc` — embedded images + license
- `images/` — original image assets copied from the VB.NET project

The original VB.NET/WPF project is left untouched in the repository root.
