# Forward-Only Document Writing

The `OpenXmlStreaming` library enables forward-only creation of OpenXML documents (.docx, .xlsx, .pptx) directly to any writable stream, including non-seekable streams. This eliminates the need for a temporary `MemoryStream` that the standard `DocumentFormat.OpenXml` `Create` methods require.

## When to Use

- Writing documents to HTTP response streams (`HttpResponse.Body`)
- Writing to network streams or cloud storage upload streams
- Generating large documents where you want to avoid buffering the entire package in memory
- Any scenario where the target stream is not seekable

## Quick Start

### Word Document

```csharp
using DocumentFormat.OpenXml.Wordprocessing;
using OpenXmlStreaming;

await using var writer = StreamingDocument.CreateWord(outputStream, leaveOpen: true);

writer.WritePart(
    new Uri("/word/document.xml", UriKind.Relative),
    "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml",
    new Document(
        new Body(
            new Paragraph(
                new Run(new Text("Hello, forward-only world!"))))));
```

### Spreadsheet

```csharp
using DocumentFormat.OpenXml.Spreadsheet;
using OpenXmlStreaming;

await using var writer = StreamingDocument.CreateSpreadsheet(outputStream);

// Write the workbook, referencing the worksheet
writer.WritePart(
    new Uri("/xl/workbook.xml", UriKind.Relative),
    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml",
    new Workbook(new Sheets(
        new Sheet { Name = "Sheet1", SheetId = 1, Id = "rId1" })),
    relationships:
    [
        new PartRelationship(
            new Uri("worksheets/sheet1.xml", UriKind.Relative),
            "http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet",
            id: "rId1"),
    ]);

// Write the worksheet
writer.WritePart(
    new Uri("/xl/worksheets/sheet1.xml", UriKind.Relative),
    "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml",
    new Worksheet(new SheetData(
        new Row(new Cell { CellValue = new CellValue("42"), DataType = CellValues.Number }))));
```

### Presentation

```csharp
using DocumentFormat.OpenXml.Presentation;
using OpenXmlStreaming;

await using var writer = StreamingDocument.CreatePresentation(outputStream);

writer.WritePart(
    new Uri("/ppt/presentation.xml", UriKind.Relative),
    "application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml",
    new Presentation(new SlideIdList()));
```

A presentation that PowerPoint will open also needs a slide master, slide layout and theme. `StreamingPresentationBuilder` (below) writes minimal defaults for those automatically.

## Core API

### OpenXmlPackageWriter

The main writer class. Created via the constructor or the typed factory methods on `StreamingDocument`. All parameters after `stream` are optional:

```csharp
// Direct construction
var writer = new OpenXmlPackageWriter(
    stream,
    leaveOpen: false,
    bufferSize: OpenXmlPackageWriter.DefaultBufferSize, // 80 KB; 0 disables buffering
    compressionLevel: CompressionLevel.Optimal);

// Typed factory methods (pre-register the officeDocument relationship as rId1)
var word = StreamingDocument.CreateWord(stream, leaveOpen, bufferSize, compressionLevel);
var spreadsheet = StreamingDocument.CreateSpreadsheet(stream, leaveOpen, bufferSize, compressionLevel);
var presentation = StreamingDocument.CreatePresentation(stream, leaveOpen, bufferSize, compressionLevel);
```

**Members:**

| Member | Description |
|--------|-------------|
| `AddRelationship(partUri, relationshipType, id?)` | Adds a package-level relationship (written to `_rels/.rels`) |
| `CreatePart(partUri, contentType)` | Creates a part and returns an `OpenXmlPartEntry` for streaming writes |
| `WritePart(partUri, contentType, rootElement, relationships?)` | One-shot: writes an element tree as a complete part |
| `FlushAsync(cancel?)` | Asynchronously flushes the internal write buffer to the target stream |
| `Dispose()` / `DisposeAsync()` | Finalizes the package: writes `_rels/.rels` and `[Content_Types].xml`, closes the ZIP, flushes the buffer |
| `DefaultBufferSize` | Default internal buffer size (81920 bytes) |

There is no public `Finish()` method; disposal is what finalizes the package. `DisposeAsync` pushes the final buffer (which contains the ZIP central directory) to the target via `WriteAsync`.

### OpenXmlPartEntry

Returned by `CreatePart`. Provides access to the part's output stream for streaming XML writing. Disposing the entry closes the part and writes its `.rels` file if any relationships were added.

```csharp
using var entry = writer.CreatePart(partUri, contentType);

// Add part-level relationships
entry.AddRelationship(targetUri, relationshipType, targetMode, id);

// Write XML content using OpenXmlWriter. OpenXmlWriter.Create(Stream) defaults
// to UTF-8 with a byte-order mark; pass a BOM-less encoding to match the parts
// that WritePart produces.
using var xmlWriter = OpenXmlWriter.Create(entry.Stream, new UTF8Encoding(false));
xmlWriter.WriteStartDocument();
xmlWriter.WriteStartElement(new Worksheet());
xmlWriter.WriteStartElement(new SheetData());
foreach (var row in GetRows())
{
    xmlWriter.WriteElement(row);
}
xmlWriter.WriteEndElement(); // SheetData
xmlWriter.WriteEndElement(); // Worksheet
```

### PartRelationship

Used with `WritePart` to declare part-level relationships inline.

```csharp
new PartRelationship(
    targetUri: new Uri("styles.xml", UriKind.Relative),
    relationshipType: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles",
    id: "rId1", // required — referenced from the part body
    targetMode: TargetMode.Internal) // default
```

### High-level builders

Three builders wrap `OpenXmlPackageWriter` and handle part URIs, relationship ids and the main part for you. Each takes the same `(stream, leaveOpen, bufferSize, compressionLevel)` constructor parameters.

| Builder | Members |
|---------|---------|
| `StreamingWorkbookBuilder` | `AddWorksheet(name, worksheet)`; `xl/workbook.xml` is written on dispose |
| `StreamingWordDocumentBuilder` | `AddStyles`, `AddNumbering`, `AddHeader`, `AddFooter` (each returns the relationship id), then an explicit `WriteDocument(document)` |
| `StreamingPresentationBuilder` | `AddSlide(slide)`; default theme/master/layout are written on the first slide, `ppt/presentation.xml` on dispose |

## Key Behaviors

- **Only one part can be open at a time.** Creating a new part auto-closes the previous one.
- **Parts cannot be modified after writing.** This is a forward-only writer.
- **Content types and package relationships are written last** (during `Dispose()`/`DisposeAsync()`), so they capture all parts.
- **The stream does not need to be seekable.** The writer uses `ZipArchive` in create mode, which emits ZIP data descriptors.
- **Parts are written as UTF-8 without a byte-order mark**, matching the Open XML SDK's own save behaviour.
- **XML serialization is synchronous.** There is no `WritePartAsync`; the async surface is `FlushAsync` and `DisposeAsync`.

## Comparison with Standard API

| | Standard `Create` | `OpenXmlStreaming` |
|---|---|---|
| Requires seekable stream | Yes | No |
| Requires `MemoryStream` | Often | Never |
| Can modify parts after creation | Yes | No |
| Can read parts | Yes | No |
| DOM support | Full | Write-only |
| `OpenXmlWriter` support | Yes | Yes |
| Memory usage for large docs | Higher | Lower |

## Platform Support

Targets `net10.0`.
