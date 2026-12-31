# DRIT.Presentation

A pure-managed, cross-platform .NET library for creating, reading, and manipulating presentation documents — **PPTX**, **PPTM**, **PPSX**, **PPSM**, and **ODP** — with full support for **charts**, **tables**, **SmartArt**, **shapes**, **animations** and **transitions**, **comments** and **speaker notes**, **audio/video media**, **digital signatures** (XML signature), **AES-256 encryption**, **VBA macros**, and **PDF/image/SVG/HTML export**.

DRIT.Presentation is built around a clean-room **OOXML (ECMA-376) and ODF implementation**: the entire stack — package model, OpenXML reader/writer, binary PPT reader, drawing model, chart hierarchy, animation timeline, and signing ceremony — is implemented in source, with no third-party presentation dependencies.

[![.NET](https://img.shields.io/badge/.NET-net48-blue.svg)](https://dotnet.microsoft.com/)
[![NuGet](https://img.shields.io/nuget/v/DRIT.Presentation.svg)](https://www.nuget.org/packages/DRIT.Presentation)
[![License: Commercial](https://img.shields.io/badge/license-Commercial-orange.svg)](#license)

---

## Table of Contents

- [What is DRIT.Presentation?](#what-is-dritpresentation)
- [Features](#features)
- [Supported File Formats](#supported-file-formats)
- [Platform Independence](#platform-independence)
- [Get Started](#get-started)
  - [Create a Presentation](#create-a-presentation)
  - [Load and Iterate Slides](#load-and-iterate-slides)
  - [Add a Table](#add-a-table)
  - [Create a Chart](#create-a-chart)
  - [Add Shapes with Fills](#add-shapes-with-fills)
  - [Add Speaker Notes](#add-speaker-notes)
  - [Add Slide Transitions](#add-slide-transitions)
  - [Find and Replace Text](#find-and-replace-text)
  - [Export to PDF](#export-to-pdf)
  - [Export Slides to Images](#export-slides-to-images)
  - [Encrypt a Presentation](#encrypt-a-presentation)
  - [Add a Digital Signature](#add-a-digital-signature)
  - [Create a Macro-Enabled Presentation](#create-a-macro-enabled-presentation)
- [Public Console Examples](#public-console-examples)
- [Security](#security)
- [Repository Contents](#repository-contents)
- [Building](#building)
- [License](#license)

---

## What is DRIT.Presentation?

DRIT.Presentation is a **pure-managed .NET PowerPoint document library**. It does not depend on Microsoft PowerPoint, Microsoft Office Interop, or any third-party presentation library. The entire stack — OOXML package model, OpenXML reader/writer, binary PPT reader, drawing model, chart hierarchy, animation timeline, transition engine, and digital-signature ceremony — is implemented in source.

Key positioning:

- **Clean-room implementation.** Written from scratch against the ECMA-376 (Office Open XML) and ODF 1.2 specifications. No code copied from Open XML SDK, Aspose.Slides, or any other library.
- **Full chart hierarchy.** 30+ chart types (Column, Bar, Line, Pie, Scatter, Bubble, Treemap, Sunburst, Waterfall, Funnel, Histogram, Map, Pareto, and more) with category labels, series, axes, legends, and 3-D rotation.
- **Complete drawing model.** Shapes (180+ auto-shapes), fills (solid, gradient, pattern, picture), lines, effects (shadow, glow, reflection), group shapes, connectors, tables with built-in styles, SmartArt, ink, and OLE objects.
- **Animation and transitions.** 20+ transition types (Fade, Push, Wipe, Morph, Wheel, Zoom) and a full animation timeline with entrance, emphasis, exit, and motion-path effects.
- **Digital signatures.** XML signatures with signer role; append and validate signatures; remove signatures.
- **Cross-format conversion.** Load PPTX, save as ODP (and vice-versa) with conversion-issue diagnostics; export to PDF, PNG/JPEG/TIFF, SVG, and HTML.
- **Integrated with DRIT.Pdf.** PDF export with compliance (PDF/A-1b, PDF/A-2b), bookmarks, and encryption.
- **Integrated with DRIT.Drawing.** Advanced graphics, font support, and image format coverage.

## Features

- **Create, load, and save** presentations from file or stream (PPTX, PPTM, PPSX, PPSM, ODP), with load options (password, encryption expectation) and cancellation support.
- **Merge & split** via `Slides.AddClone` — presentation merging and slide extraction.
- **Cross-format conversion** — load PPTX, save as ODP (and vice-versa) with conversion-issue diagnostics.
- **Slides:** add, clone, reorder, remove, and hide; add by `SlideLayoutType` (Title, TitleAndContent, Blank, SectionHeader, …) or explicit `LayoutSlide`; slide masters and layout hierarchy; sections; slide size.
- **Text and formatting:** `FormattedText` with paragraphs, runs, and rich-text formatting; character formatting (font name, size, bold, italic, underline, strikethrough, color, caps); paragraph formatting (alignment, line spacing, indentation, bullet characters); text boxes with auto-fit.
- **Find and replace:** search and replace text across all slides (plain-text and regex).
- **Shapes:** rectangles, ellipses, triangles, rounded rectangles, and 180+ auto-shapes; fills (solid, gradient, pattern, picture); lines (solid, gradient, dash patterns, arrow heads); effects (shadow, glow, reflection, soft edges, 3-D format); group shapes; connectors; pictures with crop offsets; tables with cell merging and built-in styles; SmartArt; ink; OLE objects; ActiveX controls.
- **Charts:** 30+ chart types — Column, Bar, 3-D Column, 3-D Bar, Pie, 3-D Pie, Doughnut, PieOfPie, BarOfPie, Line, 3-D Line, Area, 3-D Area, Stock, Scatter (with variants), Bubble, 3-D Bubble, Radar, FilledRadar, 3-D Surface, Wireframe 3-D Surface, Contour, Wireframe Contour, Treemap, Sunburst, BoxWhisker, Waterfall, Funnel, Histogram, Map, Pareto — with `SetCategoryLabels` and `AddSeries` for in-memory data binding; titles, legends, data labels, axes, gridlines, and 3-D rotation.
- **Animation and transitions:** 20+ transition types (Fade, Push, Wipe, Morph, Wheel, Zoom, …) with direction, speed, sound, and auto-advance timing; `AnimationTimeLine` with main sequence, interactive sequences, and text animations; entrance, emphasis, exit, and motion-path effects.
- **Media:** embed audio (fade in/out, trim, bookmarks) and video (trim, bookmarks, playback); extract embedded media bytes.
- **Comments and notes:** add, locate, and remove slide comments with author and position; modern comment threads with status; speaker notes.
- **Hyperlinks and navigation:** external URL and email links; internal slide-to-slide jumps; slide zoom, section zoom, and summary zoom frames.
- **Slide show:** loop, use timings, browse mode, custom shows; read-only recommendation.
- **Modify protection:** password-protected modification via `modifyVerifier` (SHA-512).
- **Encryption:** AES-256 (ECMA-376 Agile) PPTX encryption with password-protected opening.
- **Digital signatures:** XML signatures with signer role; append and validate signatures; remove signatures.
- **VBA macros:** `VbaProject` with modules, references, and password protection.
- **Metadata:** built-in summary (Title, Author, Subject, Keywords) and statistics; custom properties; sensitivity labels; custom XML parts.
- **Conversion:** PDF (PDF/A-1b, PDF/A-2b, bookmarks, encryption), images (PNG, JPEG, BMP, TIFF), SVG, HTML, ODP.

## Supported File Formats

| Format | Read | Write | Specification |
|---|:---:|:---:|---|
| **PPTX** | ✅ | ✅ | ECMA-376 (Office Open XML) |
| **PPTM** | ✅ | ✅ | ECMA-376 (Macro-Enabled) |
| **PPSX** | ✅ | ✅ | ECMA-376 (PowerPoint Show) |
| **PPSM** | ✅ | ✅ | ECMA-376 (Macro-Enabled Show) |
| **ODP** | ✅ | ✅ | ODF 1.2 (OpenDocument Presentation) |
| **PDF** | — | ✅ | PDF 1.5 / PDF/A-1b / PDF/A-2b |
| **PNG** | — | ✅ | Slide image export |
| **JPEG** | — | ✅ | Slide image export |
| **TIFF** | — | ✅ | Slide image export |
| **BMP** | — | ✅ | Slide image export |
| **SVG** | — | ✅ | Scalable Vector Graphics |
| **HTML** | — | ✅ | HyperText Markup Language |

> PDF, image, SVG, and HTML export are provided via the integrated **DRIT.Pdf** and **DRIT.Drawing** companions.

## Platform Independence

DRIT.Presentation is implemented in pure managed C# and targets **`net48`**, so it runs on:

- .NET Framework 4.8+
- Windows, Linux, and macOS

Its dependencies are **DRIT.Pdf** (PDF export and signing), **DRIT.Drawing** (graphics and font support), **System.Drawing.Common**, and **System.Text.Encoding.CodePages**. No Microsoft PowerPoint installation, no Office Interop, and no third-party presentation packages are required.

---

## Get Started

The `Presentation` class is the entry point for creating, loading, and saving presentations.

### Create a Presentation

```csharp
using DRIT.Presentation;
using DRIT.Presentation.Drawing;
using DRIT.Presentation.Office;

// Initialize a new presentation
var presentation = new Presentation();
var slide = presentation.AddSlide();

// Add a title text box
var title = slide.Content.AddTextBox(
    1, 1, 22, 3, ScreenMeasurementUnit.Centimeter);
title.Text = "EuroTech Summit 2026";

// Add a subtitle with rich formatting
var subtitle = slide.Content.AddTextBox(
    1, 5, 22, 2, ScreenMeasurementUnit.Centimeter);
var paragraph = subtitle.FormattedText.AddParagraph();
var run = paragraph.AddRun("The Future of Embedded AI");
run.Font.Size = 18;
run.Font.Italic = true;
run.Font.DrawingColor = DrawingColor.FromHex("#2E86AB");

// Save the presentation
presentation.Save("output.pptx");
```

## Public Console Examples

The first sixty-six standalone public examples are available in
[DRIT.Presentation.Examples.Console](DRIT.Presentation.Examples.Console/README.md).
Each project keeps its API calls in its own `Program.cs`, with no shared runtime
helper. The examples target `net48` and can run against either the released
NuGet package or the local source tree for development validation.

The example catalog covers presentation creation and reading, slide lifecycle,
cloning, sections, placeholders, preservation, templates, units, text boxes,
character and paragraph formatting, RTL text, columns, find/replace, text
geometry, shapes, pictures, tables, charts, media, OLE, ink, math, zoom,
backgrounds, themes, slide shows, metadata, labels, encryption, VBA, and PDF,
image, SVG, HTML, ODP, digital-signature, custom XML, progress/cancellation,
and font-directory export. The catalog README documents the available outputs,
local-source switch, renderer prerequisites, and current public API limitations
for SmartArt, motion-path timeline attachment, new-package theme and
modify-protection persistence, and Purview tenant enforcement.

### Load and Iterate Slides

```csharp
using DRIT.Presentation;

// Load an existing presentation
var presentation = Presentation.Load("input.pptx");

Console.WriteLine($"Slides: {presentation.Slides.Count}");

// Iterate all slides and their shapes
foreach (var slide in presentation.Slides)
{
    Console.WriteLine($"Slide {slide.SlideNumber}: {slide.Name}");
    foreach (var shape in slide.Content.Shapes)
    {
        Console.WriteLine($"  Shape: {shape.GetType().Name}");
    }
}
```

### Add a Table

```csharp
using DRIT.Presentation;
using DRIT.Presentation.Office;

var presentation = new Presentation();
var slide = presentation.AddSlide();

// Create a 5×5 table
var table = slide.Content.AddTable(
    5, 5, 1, 2, 22, 9, ScreenMeasurementUnit.Centimeter);

// Header row
string[] headers = { "Project", "Owner", "Status", "Due Date", "Budget" };
for (int col = 0; col < headers.Length; col++)
{
    table.Rows[0].Cells[col].Text.Text = headers[col];
    table.Rows[0].Cells[col].Fill.SolidColor =
        System.Drawing.Color.FromArgb(0x2E, 0x86, 0xAB);
}

// Data rows
string[][] data = {
    new[] { "Atlas",  "Sophie Müller", "On track", "2026-09-30", "120 000" },
    new[] { "Beacon", "Liam Osei",     "At risk",  "2026-07-15",  "85 000" },
    new[] { "Condor", "Yuna Park",     "Delayed",  "2026-11-01", "200 000" },
    new[] { "Delphi", "Carlos Ruiz",   "On track", "2026-08-20",  "95 000" },
};
for (int row = 0; row < data.Length; row++)
    for (int col = 0; col < data[row].Length; col++)
        table.Rows[row + 1].Cells[col].Text.Text = data[row][col];

// Apply a built-in table style
table.SetStyle(TableStyleName.MediumStyle2Accent2);

presentation.Save("table.pptx");
```

### Create a Chart

```csharp
using DRIT.Presentation;
using DRIT.Presentation.Chart.Office;
using DRIT.Presentation.Office;

var presentation = new Presentation();
var slide = presentation.AddSlide();

// Create a bar chart
var chart = slide.Content.AddChart(
    ChartType.Bar, 1, 2, 22, 14, ScreenMeasurementUnit.Centimeter);

// Bind category labels and series
chart.SetCategoryLabels(new[] { "Q1", "Q2", "Q3", "Q4" });
chart.AddSeries("Orion", new double[] { 4200, 5100, 4800, 6300 });
chart.AddSeries("Vega",  new double[] { 3100, 2900, 3600, 4200 });
chart.AddSeries("Lyra",  new double[] { 1800, 2400, 3100, 3900 });

// Set the chart title
chart.Title.FormattedText.Text = "Quarterly Revenue by Product";

presentation.Save("chart.pptx");
```

### Add Shapes with Fills

```csharp
using DRIT.Presentation;
using DRIT.Presentation.Drawing;
using DRIT.Presentation.Office;

var presentation = new Presentation();
var slide = presentation.AddSlide();

// Solid-filled rectangle
var startBox = slide.Content.AddShape(
    ShapeType.Rectangle, 1, 2, 3, 3, ScreenMeasurementUnit.Centimeter, "Start");
startBox.Fill.SolidColor = System.Drawing.Color.FromArgb(0x2E, 0x86, 0xAB);

// Ellipse with gradient fill
var banner = slide.Content.AddShape(
    ShapeType.Rect, 1, 10, 22, 4, ScreenMeasurementUnit.Centimeter);
banner.Fill.GradientStops.Add(0, DrawingColor.FromHex("#2E86AB"));
banner.Fill.GradientStops.Add(1, DrawingColor.FromHex("#A23B72"));

presentation.Save("shapes.pptx");
```

### Add Speaker Notes

```csharp
using DRIT.Presentation;
using DRIT.Presentation.Office;

var presentation = new Presentation();
var slide = presentation.AddSlide();

// Add a title
var title = slide.Content.AddTextBox(
    1, 1, 22, 3, ScreenMeasurementUnit.Centimeter);
title.Text = "Keynote: The Future of Embedded AI";

// Add speaker notes
var notesSlide = slide.AddNotes();
var notesBox = notesSlide.Content.AddTextBox(
    1, 1, 20, 8, ScreenMeasurementUnit.Centimeter);
notesBox.Text = "Remind audience of the 2025 survey results before this slide.";

presentation.Save("notes.pptx");
```

### Add Slide Transitions

```csharp
using DRIT.Presentation;
using DRIT.Presentation.Enumerations;

var presentation = Presentation.Load("input.pptx");

// Fade transition with auto-advance
presentation.Slides[0].Transition = new SlideTransitionInfo
{
    TransitionType = TransitionType.Fade,
    AdvanceOnClick = true,
    AdvanceAfterMs = 5000
};

// Push transition
presentation.Slides[1].Transition = new SlideTransitionInfo
{
    TransitionType = TransitionType.Push,
    Direction = TransitionDirection.Left
};

presentation.Save("transitions.pptx");
```

### Find and Replace Text

```csharp
using DRIT.Presentation;

var presentation = Presentation.Load("input.pptx");

// Replace across all slides
int count = presentation.Replace("EuroTech Summit 2025", "EuroTech Summit 2026");
Console.WriteLine($"Replaced {count} occurrences");

// Find all matches
var matches = presentation.FindAll("Session");
foreach (var m in matches)
    Console.WriteLine($"Slide {m.Slide.SlideNumber}: '{m.Text}'");

presentation.Save("updated.pptx");
```

### Export to PDF

```csharp
using DRIT.Presentation;

var presentation = Presentation.Load("input.pptx");

// Export entire presentation to PDF
presentation.Save("output.pdf", new PdfSaveOptions
{
    Compliance = PdfCompliance.Pdf15,
    IncludeBookmarks = true
});

// Export specific slides only
presentation.Save("slides.pdf", new PdfSaveOptions
{
    SlideIndexes = new[] { 0, 1, 2 }
});
```

### Export Slides to Images

```csharp
using DRIT.Presentation;

var presentation = Presentation.Load("input.pptx");

// Export first slide as PNG
presentation.Save("slide1.png", new ImageSaveOptions
{
    Format = ImageFormat.Png,
    SlideNumber = 1,
    Width = 1920,
    DpiX = 150
});

// Export all slides as JPEG
presentation.Save("slides.jpg", new ImageSaveOptions
{
    Format = ImageFormat.Jpeg,
    DpiX = 96
});
```

### Encrypt a Presentation

```csharp
using DRIT.Presentation;

var presentation = new Presentation();
presentation.AddSlide();

// Save with AES-256 encryption
presentation.Save("encrypted.pptx", new PptxSaveOptions
{
    EncryptionMode = PptxEncryptionMode.Ecma376Agile,
    Password = "open-password"
});

// Open with the correct password
var loaded = Presentation.Load("encrypted.pptx", "open-password");
Console.WriteLine($"Slides: {loaded.Slides.Count}");
```

### Add a Digital Signature

```csharp
using System.Security.Cryptography.X509Certificates;
using DRIT.Presentation;

var presentation = new Presentation();
presentation.AddSlide();

// Sign with a PFX certificate (XML signature)
var certificate = new X509Certificate2("certificate.pfx", "password");
presentation.SaveSigned("signed.pptx", new PptxDigitalSignatureSaveOptions
{
    Certificate = certificate,
    SignerRole = "Author"
});

// Validate on reload
var signatures = Presentation.ListDigitalSignatures("signed.pptx");
Console.WriteLine($"Signatures: {signatures.Count}");
```

### Create a Macro-Enabled Presentation

```csharp
using DRIT.Presentation;

var presentation = new Presentation();
presentation.AddSlide();

// Add a VBA module
var module = presentation.VbaProject.Modules.AddModule("SummitHelpers");
module.Code = @"
Sub ShowNextSlide()
    ActivePresentation.SlideShowWindow.View.Next
End Sub";

// Save as .pptm
presentation.Save("macros.pptm");

// Edit existing code
var loaded = Presentation.Load("macros.pptm");
var existing = loaded.VbaProject.Modules["SummitHelpers"];
existing.Code = existing.Code.Replace("ShowNextSlide", "ShowSummitTitle");
loaded.Save("macros_edited.pptm");
```

---

## Security

| Capability | Implementation |
|---|---|
| AES-256 encryption | `PptxSaveOptions` with `EncryptionMode.Ecma376Agile` and `Password` |
| Modify protection | `ModifyProtection.SetPassword()` (SHA-512, `modifyVerifier`) |
| Signing | `PptxDigitalSignatureSaveOptions` with `Certificate` and `SignerRole` |
| Append signatures | `Presentation.AppendDigitalSignatures(path, signatures)` |
| Validate signatures | `Presentation.ListDigitalSignatures(path)` |
| Remove signatures | `Presentation.RemoveDigitalSignatures(path)` |
| PDF signing | `PdfSaveOptions` via integrated DRIT.Pdf |
| PDF encryption | `PdfSaveOptions` with `Password` and `AccessPermissions` |

---

## Repository Contents

This repository contains **runnable console examples** for DRIT.Presentation. The core library is closed-source and distributed via NuGet.

| Example | Description |
|---|---|
| `GettingStarted` | Create a one-slide presentation with a title text box, save, and reload. |
| `Slides` | Slide CRUD: add, reorder, hide, access by index and ID, remove. |
| `TextBoxes` | Add text boxes with different shape geometries and multi-paragraph layout. |
| `Shapes` | Add geometric shapes with solid, gradient, and pattern fills, line formatting, and rotation. |
| `CharacterFormatting` | Per-run font properties: bold, italic, underline, size, color, strikethrough, caps. |
| `ParagraphFormatting` | Paragraph-level settings: alignment, line spacing, and bullet characters; indentation serialization is currently limited. |
| `Tables` | Create a table, populate it with data, apply a built-in table style, and set column widths. |
| `Charts` | Create bar, line, and pie charts from in-memory data arrays. |
| `Pictures` | Generate and embed an original bitmap and report picture metadata. |
| `Comments` | Add, locate, and remove slide comments with author and position. |
| `Notes` | Add speaker notes to slides and remove notes. |
| `Hyperlinks` | External URL hyperlinks, internal slide-to-slide jumps, and email links. |
| `Transitions` | Set slide transition type, speed, sound, and advance timing. |
| `FindAndReplace` | Text search and replacement across all slides (plain-text and regex). |
| `DocumentProperties` | Read and write built-in summary properties and custom document properties. |
| `Sections` | Organize slides into named sections and create a section zoom frame. |
| `Media` | Embed audio and video content, set playback properties, and extract embedded bytes. |
| `SlideShow` | Slide-show setup: loop, use timings, browse mode, custom shows, and read-only recommendation. |
| `Protection` | PPTX password encryption and write-protection (modify verifier). |
| `VBA` | Create a VBA module, add code, and edit existing code in a macro-enabled presentation. |
| `ConvertToPdf` | Export a presentation to PDF with compliance and bookmark options. |
| `ConvertToXps` | Export a presentation to XPS. |
| `LoadUntrustedFiles` | Limit what a file may expand to and list what could not be read. |
| `ConvertToImage` | Export slides as PNG, JPEG, and TIFF images. |
| `ShapeFills` | Compare solid, gradient, and pattern shape fills. |
| `LineFormatting` | Configure line width, dash, compound, join, and arrow styles. |
| `ShapeEffects` | Apply shadow, glow, reflection, and soft-edge effects. |
| `Shape3D` | Configure 3-D camera, material, lighting, and bevel settings. |
| `Connectors` | Attach connector endpoints to named shapes. |
| `GeometryPaths` | Build and round-trip a custom geometry path. |
| `PictureFormatting` | Format a picture with crop, rotation, stretch, and outline settings. |
| `GroupShapes` | Enumerate public group content and report the group-creation boundary. |
| `ShapeLocks` | Apply granular shape editing locks. |
| `TableFormatting` | Format table cells, borders, alignment, rows, and columns. |
| `TableRowsColumns` | Add, insert, remove, and enumerate table rows and columns. |
| `BarChart` | Create a clustered column chart from in-memory series. |
| `LineChart` | Create and reload a multi-series line chart. |
| `PieChart` | Create and format a revenue-share pie chart. |
| `ScatterChart` | Create a scatter chart with X/Y ranges and formatted axes. |
| `ModernCharts` | Construct modern chart types; data population is currently unavailable publicly. |
| `ChartFormatting` | Format chart titles, axes, gridlines, labels, and data points. |
| `ChartModify` | Load, modify, save, and reload a chart through the public collection. |

## Building

Each example is a standalone console project. Open the individual `.csproj` in Visual Studio 2022 (17.10+) or build from the command line.

The examples reference the **DRIT.Presentation**, **DRIT.Pdf**, and **DRIT.Drawing** NuGet packages from the rolling `26.*` line. The exact versions resolved during validation are recorded in release notes.

```bash
cd GettingStarted
dotnet add package DRIT.Presentation --version 26.*
dotnet run
```

Or build all examples at once (if a solution file is provided):

```bash
dotnet build DRIT.Presentation.Examples.sln -c Release
```

The examples target `net48` to match the DRIT.Presentation package.

## License

DRIT.Presentation is a **closed-source, commercial product** of DR-IT Ltd. The examples in this repository are provided for evaluation and learning. See the [product page](https://www.dritsoftware.com/drit-presentation/) for licensing terms.

[Home](https://www.dritsoftware.com) | [Product Page](https://www.dritsoftware.com/drit-presentation/) | [NuGet](https://www.nuget.org/packages/DRIT.Presentation)
