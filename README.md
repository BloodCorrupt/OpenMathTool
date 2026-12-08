# OpenMathTool

A fast, native Windows equation editor and Microsoft Word add-in built with **.NET 10** and **Avalonia UI**, offering **1:1 MathType 7.0 (`Equation.DSMT4`) OLE2 compatibility**, crisp vector Windows Metafile (`.wmf`) Word output, and full Unicode/Bangla math typography.

![OpenMathTool Equation Studio](docs/screenshots/studio-light.png)

## Features

- **1:1 MathType 7.0 Bidirectional Compatibility (`Equation.DSMT4`)**:
  - Generates native OLE2 Compound Files (`Root Entry` CLSID `{0002CE03-0000-0000-C000-000000000046}`, `\u0001CompObj`, `\u0001Ole`, `\u0003ObjInfo`, and `Equation Native` MTEF v5).
  - Equations inserted by OpenMathTool can be double-clicked and edited directly inside MathType 7.0 in Microsoft Word 2007–365, and existing MathType OLE objects can be opened and edited in OpenMathTool.
- **Crisp Vector Word Output (WMF)**:
  - Emits native Aldus Placeable Windows Metafiles (`META_CREATEFONTINDIRECT` + `META_EXTTEXTOUT` using `Times New Roman` and `Symbol` stretchy delimiter stacks) for razor-sharp ClearType rendering at any zoom level in Microsoft Word.
- **Equation Studio UI**:
  - Clean 7-tab grouped ribbon (`Home`, `Algebra`, `Calculus`, `Matrices`, `Symbols`, `Greek`, `Accents`), `Examples ▾`, and `Ctrl+K` symbol/template search.
  - Live **Microsoft Word** inline/display preview panel alongside the interactive canvas.
  - Bidirectional **LaTeX**, **MathML**, **OMML**, **SVG**, and **MTEF v5** conversion.
- **Multilingual & Bangla Math Support**:
  - Coalesces Bangla Unicode conjuncts and renders mixed Bangla (`Nirmala UI`), Latin math (`Times New Roman`), and operators (`Cambria Math` / `Symbol`) seamlessly.
- **Single-File Windows Installer**:
  - Self-contained `OpenMathTool-Setup.exe` that deploys the desktop editor, x86/x64 Word COM add-in, and `OpenMathTool.dotm` template without requiring PowerShell.

## Architecture

| Project | Description |
|---|---|
| `src/OpenMathTool.Core` | Math AST, LaTeX / MathML / OMML / SVG / MTEF v5 converters, `OleCompoundFileWriter`, and `.docx` `EquationDetector` |
| `src/OpenMathTool.App` | Avalonia UI Equation Studio, `MathCanvasControl`, `EquationBitmapRenderer` (PNG UI preview + native WMF Word emitter), and Word CLI bridge |
| `src/OpenMathTool.WordAddin` | COM add-in (x86 & x64) and Word OOXML/VML integration |
| `src/OpenMathTool.WordTemplate` | Microsoft Word `.dotm` ribbon template and VBA macro integration |
| `src/OpenMathTool.Installer` | Single-file self-contained Windows installer (`OpenMathTool-Setup.exe`) |

## Getting Started

### Prerequisites
- [.NET 10 SDK](https://dotnet.microsoft.com/download) (Windows)

### Build & Test
```bat
build.bat
```
This builds `OpenMathTool.slnx` in `Release` configuration and runs all unit tests (`OpenMathTool.Core.Tests`, `OpenMathTool.WordAddin.Tests`, and `OpenMathTool.Installer.Tests`).

### Package Installer
```bat
pack-setup.bat
```
Publishes the desktop app, x86/x64 Word add-ins, and `.dotm` template into a single-file installer at `dist\OpenMathTool-Setup.exe`.

## Credits & Acknowledgments

- **[BetterMathType](https://github.com/mki169/bettermathtype)** — Inspiration for the Equation Studio layout, grouped ribbon design, and live Microsoft Word preview experience.
- **[mathtypejx](https://github.com/a917470154/mathtypejx)** — Reference implementation for MathType's binary MTEF / `Equation Native` structure and record encoding.

## License

This project is licensed under the [MIT License](LICENSE).
