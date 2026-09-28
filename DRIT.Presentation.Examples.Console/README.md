# DRIT.Presentation Examples

Each folder is an independent console application demonstrating one public
DRIT.Presentation API workflow. Examples keep their paths, input generation,
save/load calls, and console output in their own `Program.cs` so the API usage
is visible at the point of use.

Projects consume the released `DRIT.Presentation`, `DRIT.Pdf`, and `DRIT.Drawing` NuGet packages from the rolling `26.*` line. Run commands from the public repository root:

```powershell
dotnet run --project .\DRIT.Presentation.Examples.Console\GettingStarted\GettingStarted.csproj -f net48
dotnet run --project .\DRIT.Presentation.Examples.Console\Shapes\Shapes.csproj -f net48
```


Outputs are written to this directory's `Out` folder. Input fixtures used by
load-based examples are written to or read from `In`.

The paragraph example uses bullet, alignment, spacing, and line-spacing settings
that currently save successfully. `SpecialIndentation` remains omitted because
the current writer does not safely serialize its public indentation value.

## Examples 1-20

| # | Project | Focus |
|---:|---|---|
| 1 | `GettingStarted` | Create, save, and reload |
| 2 | `Reading` | Iterate slides and text |
| 3 | `Slides` | Slide lifecycle |
| 4 | `Cloning` | Clone slides |
| 5 | `Sections` | Named slide sections |
| 6 | `SlideSize` | Slide dimensions |
| 7 | `Placeholders` | Layout placeholders |
| 8 | `Preservation` | Load, edit, and reload |
| 9 | `Templates` | Replace template text |
| 10 | `UnitConversion` | Screen measurement units |
| 11 | `TextBoxes` | Text frames and paragraphs |
| 12 | `CharacterFormatting` | Run-level formatting |
| 13 | `ParagraphFormatting` | Paragraph layout and bullets |
| 14 | `RightToLeftText` | RTL text |
| 15 | `TextColumns` | Text columns |
| 16 | `FindAndReplace` | Text replacement |
| 17 | `RegexFindAndReplace` | Regex text replacement |
| 18 | `HighlightText` | Text highlighting |
| 19 | `TextCoordinates` | Text geometry |
| 20 | `Shapes` | Shapes and fills |

`TextColumns` demonstrates the public in-memory properties and writes a sample
file. The current library does not yet provide a verified public save/reload
round trip for column settings, so the program reports the authored values
rather than claiming persistence.

## Examples 21-40

| # | Project | Focus |
|---:|---|---|
| 21 | `ShapeFills` | Solid, gradient, and pattern fills |
| 22 | `LineFormatting` | Width, dash, compound, join, and arrow styles |
| 23 | `ShapeEffects` | Shadow, glow, reflection, and soft edges |
| 24 | `Shape3D` | 3-D camera, lighting, material, and bevel settings |
| 25 | `Connectors` | Named-shape connector endpoints |
| 26 | `GeometryPaths` | Custom move, line, and close path segments |
| 27 | `Pictures` | Generate and embed an original bitmap |
| 28 | `PictureFormatting` | Crop, rotation, stretch offsets, and outline |
| 29 | `GroupShapes` | Public group enumeration and capability reporting |
| 30 | `ShapeLocks` | Granular shape editing locks |
| 31 | `Tables` | Table content, style, and column widths |
| 32 | `TableFormatting` | Cell fills, borders, alignment, and row formatting |
| 33 | `TableRowsColumns` | Runtime row and column changes |
| 34 | `BarChart` | Clustered column chart with multiple series |
| 35 | `LineChart` | Multi-series trend chart and title |
| 36 | `PieChart` | Revenue-share slices, angle, and explosion |
| 37 | `ScatterChart` | Workbook-free literal X/Y series and axis bounds |
| 38 | `ModernCharts` | Treemap, sunburst, waterfall, funnel, and histogram construction |
| 39 | `ChartFormatting` | Titles, axes, gridlines, labels, and data points |
| 40 | `ChartModify` | Load, update, add series, save, and reload |

The current public API exposes group enumeration but not group creation, so
`GroupShapes` reports that boundary. Modern chart types can be constructed and
preserved, but the current public API does not expose data population for them.

## Examples 41-60

| # | Project | Focus |
|---:|---|---|
| 41 | `MotionPaths` | Attach and serialize a custom motion-path animation |
| 42 | `SmartArt` | SmartArt inspection capability reporting |
| 43 | `Media` | Audio/video embedding and playback settings |
| 44 | `OleObjects` | Embedded OLE payloads |
| 45 | `Ink` | Ink traces, brush settings, and attachment |
| 46 | `MathShapes` | OMML equation creation and reload |
| 47 | `ZoomFrames` | Slide, section, and summary zoom frames |
| 48 | `SlideBackground` | Solid and gradient backgrounds |
| 49 | `Themes` | Theme fonts and accent settings |
| 50 | `SlideShow` | Looping, timings, browse mode, and custom shows |
| 51 | `DocumentProperties` | Summary and custom document properties |
| 52 | `SensitivityLabels` | Sensitivity-label metadata |
| 53 | `Encryption` | ECMA-376 Agile PPTX encryption |
| 54 | `WriteProtection` | Modify-protection model and removal workflow |
| 55 | `VBA` | Macro-enabled package and VBA module creation |
| 56 | `ConvertToPdf` | PDF 1.5 export with bookmarks |
| 57 | `ConvertToPdfA` | PDF/A-2b archival export |
| 58 | `ConvertToImage` | Multi-slide PNG export with a path token |
| 59 | `ConvertToSvg` | SVG export with embedded images |
| 60 | `ConvertToHtml` | Responsive HTML export |

These examples generate their own small inputs, so they run without vendor
fixtures. `SmartArt` reports the inspection surface because the public API does
not construct a complete rendered SmartArt diagram. `MotionPaths` attaches the
public path model to a slide animation and writes a PowerPoint-readable
`p:animMotion` timing node. The `Themes` and
`WriteProtection` examples also report their authored model state: newly
generated packages currently reload the source theme/protection defaults.
Sensitivity-label recognition and enforcement remain external Microsoft
Purview tenant behavior.

The export examples require the local renderer, available fonts, and the
library license configuration used by the host application.

## Examples 61-66

| # | Project | Focus |
|---:|---|---|
| 61 | `ConvertToOdp` | PPTX to OpenDocument Presentation conversion |
| 62 | `DigitalSignature` | Self-signed PPTX signature creation and listing |
| 63 | `AppendSignature` | Append and remove PPTX signatures |
| 64 | `CustomXml` | Custom XML part add, reload, and removal |
| 65 | `ProgressAndCancellation` | Save progress and cooperative cancellation |
| 66 | `FontDirectory` | Custom font directory for PDF and image export |

`DigitalSignature` and `AppendSignature` generate short-lived self-signed
certificates at runtime, so no PFX file or secret is required. Production
signing should replace those certificates with a trusted certificate. The
export examples require the local renderer, available fonts, and the library
license configuration used by the host application.
