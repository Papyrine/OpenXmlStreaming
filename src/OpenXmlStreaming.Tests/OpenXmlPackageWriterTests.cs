using DocumentFormat.OpenXml.Wordprocessing;
using P = DocumentFormat.OpenXml.Presentation;
using S = DocumentFormat.OpenXml.Spreadsheet;
// ReSharper disable MethodHasAsyncOverload

public class OpenXmlPackageWriterTests
{
    [Test]
    public async Task WriteMinimalDocx_RoundTrips()
    {
        using var stream = new MemoryStream();

        await using (var writer = new OpenXmlPackageWriter(stream, leaveOpen: true))
        {
            writer.AddRelationship(
                new("/word/document.xml", UriKind.Relative),
                "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument",
                "rId1");

            writer.WritePart(
                new("/word/document.xml", UriKind.Relative),
                "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml",
                new Document(new Body(new Paragraph(new Run(new Text("Hello!"))))));
        }

        stream.Position = 0;
        using var doc = WordprocessingDocument.Open(stream, false);
        await Assert.That(doc.MainDocumentPart).IsNotNull();
        await Assert.That(doc.MainDocumentPart!.Document).IsNotNull();
        await Assert.That(doc.MainDocumentPart.Document!.Body!.InnerText).IsEqualTo("Hello!");
        stream.Position = 0;

        await Verify(stream, extension: "docx")
            .Snapshot(
                """
                {
                  Text: Hello!
                }
                """);
    }

    [Test]
    public async Task CreateWord_RoundTrips()
    {
        using var stream = new MemoryStream();

        await using (var writer = StreamingDocument.CreateWord(stream, leaveOpen: true))
        {
            writer.WritePart(
                new("/word/document.xml", UriKind.Relative),
                "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml",
                new Document(new Body(new Paragraph(new Run(new Text("Forward-only!"))))));
        }

        stream.Position = 0;

        using var doc = WordprocessingDocument.Open(stream, false);
        await Assert.That(doc.MainDocumentPart!.Document!.Body!.InnerText).IsEqualTo("Forward-only!");
        stream.Position = 0;

        await Verify(stream, extension: "docx")
            .Snapshot(
                """
                {
                  Text: Forward-only!
                }
                """);
    }

    [Test]
    public async Task WriteToNonSeekableStream()
    {
        using var stream = new MemoryStream();
        await using var nonSeekable = new NonSeekableStream(stream);

        await using (var writer = new OpenXmlPackageWriter(nonSeekable, leaveOpen: true))
        {
            writer.AddRelationship(
                new("/word/document.xml", UriKind.Relative),
                "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument",
                "rId1");

            writer.WritePart(
                new("/word/document.xml", UriKind.Relative),
                "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml",
                new Document(new Body(new Paragraph(new Run(new Text("Non-seekable!"))))));
        }

        stream.Position = 0;

        using var doc = WordprocessingDocument.Open(stream, false);
        await Assert.That(doc.MainDocumentPart!.Document!.Body!.InnerText).IsEqualTo("Non-seekable!");
        stream.Position = 0;

        await Verify(stream, extension: "docx")
            .Snapshot(
                """
                {
                  Text: Non-seekable!
                }
                """);
    }

    [Test]
    public async Task CreatePart_WithOpenXmlWriter()
    {
        using var stream = new MemoryStream();

        await using (var writer = new OpenXmlPackageWriter(stream, leaveOpen: true))
        {
            writer.AddRelationship(
                new("/word/document.xml", UriKind.Relative),
                "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument",
                "rId1");

            using var entry = writer.CreatePart(
                new("/word/document.xml", UriKind.Relative),
                "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml");

            using var xmlWriter = OpenXmlWriter.Create(entry.Stream, new UTF8Encoding(false));
            xmlWriter.WriteStartDocument();
            xmlWriter.WriteStartElement(new Document());
            xmlWriter.WriteStartElement(new Body());
            xmlWriter.WriteElement(new Paragraph(new Run(new Text("Streamed!"))));
            xmlWriter.WriteEndElement();
            xmlWriter.WriteEndElement();
        }

        stream.Position = 0;

        using var doc = WordprocessingDocument.Open(stream, false);
        await Assert.That(doc.MainDocumentPart!.Document!.Body!.InnerText).IsEqualTo("Streamed!");
        stream.Position = 0;

        await Verify(stream, extension: "docx")
            .Snapshot(
                """
                {
                  Text: Streamed!
                }
                """);
    }

    [Test]
    public async Task PartRelationships_AreWritten()
    {
        using var stream = new MemoryStream();

        await using (var writer = new OpenXmlPackageWriter(stream, leaveOpen: true))
        {
            writer.AddRelationship(
                new("/word/document.xml", UriKind.Relative),
                "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument",
                "rId1");

            using (var entry = writer.CreatePart(
                       new("/word/document.xml", UriKind.Relative),
                       "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"))
            {
                entry.AddRelationship(
                    new("styles.xml", UriKind.Relative),
                    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles",
                    id: "rId1");

                using var xmlWriter = OpenXmlWriter.Create(entry.Stream, new UTF8Encoding(false));
                xmlWriter.WriteStartDocument();
                xmlWriter.WriteStartElement(new Document());
                xmlWriter.WriteStartElement(new Body());
                xmlWriter.WriteEndElement();
                xmlWriter.WriteEndElement();
            }

            writer.WritePart(
                new("/word/styles.xml", UriKind.Relative),
                "application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml",
                new Styles());
        }

        stream.Position = 0;

        using var doc = WordprocessingDocument.Open(stream, false);
        var rels = doc.MainDocumentPart!.GetPartsOfType<StyleDefinitionsPart>();
        await Assert.That(rels).IsNotEmpty();
        stream.Position = 0;

        await Verify(stream, extension: "docx")
            .Snapshot("{}");
    }

    [Test]
    public async Task DuplicatePartUri_Throws()
    {
        using var stream = new MemoryStream();
        using var writer = new OpenXmlPackageWriter(stream);

        writer.WritePart(
            new("/word/document.xml", UriKind.Relative),
            "application/xml",
            new Document());

        await Assert.That(() =>
            writer.WritePart(
                new("/word/document.xml", UriKind.Relative),
                "application/xml",
                new Document())).ThrowsExactly<InvalidOperationException>();
    }

    [Test]
    public async Task OperationsAfterFinish_Throw()
    {
        using var stream = new MemoryStream();
        var writer = new OpenXmlPackageWriter(stream, leaveOpen: true);
        writer.Finish();

        await Assert.That(() =>
            writer.AddRelationship(new("/foo.xml", UriKind.Relative), "type")).ThrowsExactly<InvalidOperationException>();

        await Assert.That(() =>
            writer.CreatePart(new("/foo.xml", UriKind.Relative), "type")).ThrowsExactly<InvalidOperationException>();
    }

    [Test]
    public async Task AutoDisposesPreviousPartEntry()
    {
        using var stream = new MemoryStream();

        using var writer = new OpenXmlPackageWriter(stream, leaveOpen: true);

        writer.AddRelationship(
            new("/word/document.xml", UriKind.Relative),
            "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument",
            "rId1");

        var entry1 = writer.CreatePart(
            new("/word/document.xml", UriKind.Relative),
            "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml");

        using (var xmlWriter = OpenXmlWriter.Create(entry1.Stream, new UTF8Encoding(false)))
        {
            xmlWriter.WriteStartDocument();
            xmlWriter.WriteStartElement(new Document());
            xmlWriter.WriteEndElement();
        }

        var entry2 = writer.CreatePart(
            new("/word/styles.xml", UriKind.Relative),
            "application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml");

        await Assert.That(() => _ = entry1.Stream).ThrowsExactly<ObjectDisposedException>();

        entry2.Dispose();
    }

    [Test]
    public async Task CreateSpreadsheet_RoundTrips()
    {
        using var stream = new MemoryStream();

        await using (var writer = StreamingDocument.CreateSpreadsheet(stream, leaveOpen: true))
        {
            writer.WritePart(
                new("/xl/workbook.xml", UriKind.Relative),
                "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml",
                new S.Workbook(
                    new S.Sheets(new S.Sheet
                    {
                        Name = "Sheet1",
                        SheetId = 1,
                        Id = "rId1"
                    })),
                [
                    new(
                        new("worksheets/sheet1.xml", UriKind.Relative),
                        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet",
                        id: "rId1")
                ]);

            writer.WritePart(
                new("/xl/worksheets/sheet1.xml", UriKind.Relative),
                "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml",
                new S.Worksheet(new S.SheetData(
                    new S.Row(new S.Cell
                    {
                        CellValue = [with("42")],
                        DataType = S.CellValues.Number
                    }))));
        }

        stream.Position = 0;

        using var doc = SpreadsheetDocument.Open(stream, false);
        await Assert.That(doc.WorkbookPart!.Workbook!.Sheets!).IsNotEmpty();
        stream.Position = 0;

        await Verify(stream, extension: "xlsx");
    }

    [Test]
    public async Task CreatePresentation_RoundTrips()
    {
        using var stream = new MemoryStream();

        await using (var writer = StreamingDocument.CreatePresentation(stream, leaveOpen: true))
        {
            writer.WritePart(
                new("/ppt/presentation.xml", UriKind.Relative),
                "application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml",
                new P.Presentation(new P.SlideIdList()));
        }

        stream.Position = 0;

        using var doc = PresentationDocument.Open(stream, false);
        await Assert.That(doc.PresentationPart!.Presentation).IsNotNull();
        stream.Position = 0;

        await Verify(stream, extension: "pptx")
            .Snapshot("{}");
    }

    [Test]
    public async Task ExternalRelationship_IsWritten()
    {
        using var stream = new MemoryStream();

        await using (var writer = new OpenXmlPackageWriter(stream, leaveOpen: true))
        {
            writer.AddRelationship(
                new("/word/document.xml", UriKind.Relative),
                "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument",
                "rId1");

            using var entry = writer.CreatePart(
                new("/word/document.xml", UriKind.Relative),
                "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml");

            entry.AddRelationship(
                new("https://example.com", UriKind.Absolute),
                "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink",
                TargetMode.External,
                "rId1");

            using var xmlWriter = OpenXmlWriter.Create(entry.Stream, new UTF8Encoding(false));
            xmlWriter.WriteStartDocument();
            xmlWriter.WriteStartElement(new Document());
            xmlWriter.WriteStartElement(new Body());
            xmlWriter.WriteEndElement();
            xmlWriter.WriteEndElement();
        }

        stream.Position = 0;

        using var doc = WordprocessingDocument.Open(stream, false);
        await Assert.That(doc.MainDocumentPart!.HyperlinkRelationships).IsNotEmpty();
        stream.Position = 0;

        await Verify(stream, extension: "docx")
            .Snapshot("{}");
    }

    [Test]
    public async Task PartEntry_RootLevelPart_WritesRelsAtPackageRoot()
    {
        using var stream = new MemoryStream();

        await using (var writer = new OpenXmlPackageWriter(stream, leaveOpen: true))
        {
            using var entry = writer.CreatePart(new("/root.xml", UriKind.Relative), "application/xml");
            entry.AddRelationship(new("other.xml", UriKind.Relative), "type", id: "rId1");
        }

        stream.Position = 0;
        await using var archive = new ZipArchive(stream, ZipArchiveMode.Read);
        var relsEntry = archive.GetEntry("_rels/root.xml.rels");
        await Assert.That(relsEntry).IsNotNull();

        await using var relsStream = relsEntry!.Open();
        using var reader = new StreamReader(relsStream);
        var xml = await reader.ReadToEndAsync();
        await Assert.That(xml).Contains("Target=\"other.xml\"");
    }

    [Test]
    public async Task WrittenParts_HaveNoByteOrderMark()
    {
        using var stream = new MemoryStream();

        await using (var writer = StreamingDocument.CreateWord(stream, leaveOpen: true))
        {
            writer.WritePart(
                new("/word/document.xml", UriKind.Relative),
                "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml",
                new Document(new Body(new Paragraph(new Run(new Text("No BOM!"))))),
                [
                    new(
                        new("styles.xml", UriKind.Relative),
                        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles",
                        id: "rId1")
                ]);

            writer.WritePart(
                new("/word/styles.xml", UriKind.Relative),
                "application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml",
                new Styles());
        }

        stream.Position = 0;
        await using var archive = new ZipArchive(stream, ZipArchiveMode.Read);

        var entryNames = archive.Entries.Select(_ => _.FullName).ToList();
        await Assert.That(entryNames).Contains("[Content_Types].xml");
        await Assert.That(entryNames).Contains("_rels/.rels");
        await Assert.That(entryNames).Contains("word/_rels/document.xml.rels");
        await Assert.That(entryNames).Contains("word/document.xml");
        await Assert.That(entryNames).Contains("word/styles.xml");

        foreach (var entry in archive.Entries)
        {
            await using var entryStream = entry.Open();
            var prefix = new byte[3];
            var read = await entryStream.ReadAtLeastAsync(prefix, prefix.Length, throwOnEndOfStream: false);

            await Assert.That(read).IsEqualTo(prefix.Length);
            await Assert.That(prefix.SequenceEqual(Encoding.UTF8.Preamble.ToArray()))
                .IsFalse()
                .Because($"'{entry.FullName}' must not start with a UTF-8 byte-order mark");
            await Assert.That(prefix[0]).IsEqualTo((byte)'<');
        }
    }

    [Test]
    public async Task CompressionLevel_NoCompression_StoresEntriesUncompressed()
    {
        var optimal = await WriteRepetitiveDocument(CompressionLevel.Optimal);
        var stored = await WriteRepetitiveDocument(CompressionLevel.NoCompression);

        await Assert.That(stored.Length).IsGreaterThan(optimal.Length);

        using var stream = new MemoryStream(stored);
        await using var archive = new ZipArchive(stream, ZipArchiveMode.Read);
        foreach (var entry in archive.Entries)
        {
            await Assert.That(entry.CompressedLength)
                .IsEqualTo(entry.Length)
                .Because($"'{entry.FullName}' should be stored uncompressed");
        }

        stream.Position = 0;
        using var document = WordprocessingDocument.Open(stream, false);
        await Assert.That(document.MainDocumentPart!.Document!.Body!.ChildElements.Count).IsEqualTo(200);
    }

    static async Task<byte[]> WriteRepetitiveDocument(CompressionLevel compressionLevel)
    {
        using var stream = new MemoryStream();

        await using (var writer = StreamingDocument.CreateWord(stream, leaveOpen: true, compressionLevel: compressionLevel))
        {
            var paragraphs = Enumerable.Range(0, 200)
                .Select(_ => new Paragraph(new Run(new Text("Repeated text compresses well."))));

            writer.WritePart(
                new("/word/document.xml", UriKind.Relative),
                "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml",
                new Document(new Body(paragraphs)));
        }

        return stream.ToArray();
    }

    [Test]
    public async Task AddRelationship_AutoGeneratesId()
    {
        using var stream = new MemoryStream();
        await using var writer = new OpenXmlPackageWriter(stream);
        var id = writer.AddRelationship(new("/foo.xml", UriKind.Relative), "type");
        await Assert.That(id).StartsWith("rId");
    }

    [Test]
    public async Task PartEntry_AddRelationship_AutoGeneratesId()
    {
        using var stream = new MemoryStream();
        await using var writer = new OpenXmlPackageWriter(stream);
        using var entry = writer.CreatePart(new("/foo.xml", UriKind.Relative), "text/xml");
        var id = entry.AddRelationship(new("bar.xml", UriKind.Relative), "type");
        await Assert.That(id).StartsWith("rId");
    }

    [Test]
    public async Task PartEntry_AddRelationship_AfterDispose_Throws()
    {
        using var stream = new MemoryStream();
        using var writer = new OpenXmlPackageWriter(stream);
        var entry = writer.CreatePart(new("/foo.xml", UriKind.Relative), "text/xml");
        entry.Dispose();
        await Assert.That(() =>
            entry.AddRelationship(new("bar.xml", UriKind.Relative), "type")).ThrowsExactly<ObjectDisposedException>();
    }

    [Test]
    public void FinishCalledTwice_DoesNotThrow()
    {
        using var stream = new MemoryStream();
        var writer = new OpenXmlPackageWriter(stream, leaveOpen: true);
        writer.Finish();
        writer.Finish();
        writer.Dispose();
    }

    [Test]
    public async Task PartRelationship_Properties()
    {
        var uri = new Uri("foo.xml", UriKind.Relative);
        var rel = new PartRelationship(uri, "type", "rId1", TargetMode.External);
        await Assert.That(rel.TargetUri).IsEqualTo(uri);
        await Assert.That(rel.RelationshipType).IsEqualTo("type");
        await Assert.That(rel.TargetMode).IsEqualTo(TargetMode.External);
        await Assert.That(rel.Id).IsEqualTo("rId1");
    }

    [Test]
    public async Task PartRelationship_DefaultTargetMode()
    {
        var rel = new PartRelationship(new("foo.xml", UriKind.Relative), "type", "rId1");
        await Assert.That(rel.TargetMode).IsEqualTo(TargetMode.Internal);
    }

    [Test]
    public async Task DisposeAsync_FlushesFinalBufferAsynchronously()
    {
        using var stream = new MemoryStream();
        var tracker = new SyncAsyncTrackingStream(stream);

        await using (var writer = new OpenXmlPackageWriter(tracker, leaveOpen: true))
        {
            writer.AddRelationship(
                new("/word/document.xml", UriKind.Relative),
                "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument",
                "rId1");

            writer.WritePart(
                new("/word/document.xml", UriKind.Relative),
                "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml",
                new Document(new Body(new Paragraph(new Run(new Text("Async!"))))));
        }

        // DisposeAsync must flush the tail of the buffer (at minimum the ZIP
        // central directory) via WriteAsync — that's the whole point of the
        // async surface. ZipArchive may also trigger some intermediate sync
        // flushes via Flush() calls, so we don't assert SyncWriteCalls == 0.
        using (Assert.Multiple())
        {
            await Assert.That(tracker.AsyncWriteCalls).IsGreaterThanOrEqualTo(1).Because("DisposeAsync should flush via WriteAsync at least once");
            await Assert.That(tracker.TotalBytesWritten).IsGreaterThan(0);
        }

        stream.Position = 0;
        using var doc = WordprocessingDocument.Open(stream, false);
        await Assert.That(doc.MainDocumentPart!.Document!.Body!.InnerText).IsEqualTo("Async!");
    }

    [Test]
    public async Task Dispose_FlushesFinalBufferSynchronously()
    {
        using var stream = new MemoryStream();
        var tracker = new SyncAsyncTrackingStream(stream);

        using (var writer = new OpenXmlPackageWriter(tracker, leaveOpen: true))
        {
            writer.AddRelationship(
                new("/word/document.xml", UriKind.Relative),
                "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument",
                "rId1");

            writer.WritePart(
                new("/word/document.xml", UriKind.Relative),
                "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml",
                new Document(new Body(new Paragraph(new Run(new Text("Sync!"))))));
        }

        // Sync disposal routes the final flush through sync Write.
        using (Assert.Multiple())
        {
            await Assert.That(tracker.SyncWriteCalls).IsGreaterThanOrEqualTo(1).Because("Sync Dispose should flush via Write");
            await Assert.That(tracker.AsyncWriteCalls).IsZero().Because("Sync Dispose should not touch the async path");
        }
    }

    [Test]
    public async Task BufferSize_Zero_WritesReachTargetDuringWritePart()
    {
        using var stream = new MemoryStream();
        var tracker = new SyncAsyncTrackingStream(stream);

        await using var writer = new OpenXmlPackageWriter(tracker, leaveOpen: true, bufferSize: 0);

        writer.AddRelationship(
            new("/word/document.xml", UriKind.Relative),
            "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument",
            "rId1");

        writer.WritePart(
            new("/word/document.xml", UriKind.Relative),
            "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml",
            new Document(new Body(new Paragraph(new Run(new Text("Unbuffered!"))))));

        // With no buffer, ZipArchive's writes land on the target immediately
        // during WritePart — they're not deferred to DisposeAsync. This is
        // the distinguishing property of bufferSize: 0.
        await Assert.That(tracker.TotalBytesWritten).IsGreaterThan(0).Because("Writes should reach the target during WritePart, not deferred");
    }

    [Test]
    public async Task BufferSize_Zero_RoundTrips()
    {
        using var stream = new MemoryStream();

        await using (var writer = new OpenXmlPackageWriter(stream, leaveOpen: true, bufferSize: 0))
        {
            writer.AddRelationship(
                new("/word/document.xml", UriKind.Relative),
                "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument",
                "rId1");

            writer.WritePart(
                new("/word/document.xml", UriKind.Relative),
                "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml",
                new Document(new Body(new Paragraph(new Run(new Text("Unbuffered!"))))));
        }

        stream.Position = 0;
        using var doc = WordprocessingDocument.Open(stream, false);
        await Assert.That(doc.MainDocumentPart!.Document!.Body!.InnerText).IsEqualTo("Unbuffered!");
    }

    [Test]
    public async Task BufferSize_Small_SpillsSyncThenAsyncFlush()
    {
        using var stream = new MemoryStream();
        var tracker = new SyncAsyncTrackingStream(stream);

        // 64-byte buffer — far smaller than any part's payload — forces
        // sync spill flushes while ZipArchive is writing, then a final
        // async flush when DisposeAsync runs.
        await using (var writer = new OpenXmlPackageWriter(tracker, leaveOpen: true, bufferSize: 64))
        {
            writer.AddRelationship(
                new("/word/document.xml", UriKind.Relative),
                "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument",
                "rId1");

            writer.WritePart(
                new("/word/document.xml", UriKind.Relative),
                "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml",
                new Document(new Body(new Paragraph(new Run(new Text("Spilled!"))))));
        }

        using (Assert.Multiple())
        {
            await Assert.That(tracker.SyncWriteCalls).IsGreaterThan(0).Because("Small buffer should spill sync while writing");
            await Assert.That(tracker.AsyncWriteCalls).IsGreaterThanOrEqualTo(1).Because("Final flush during DisposeAsync should still be async");
        }

        stream.Position = 0;
        using var doc = WordprocessingDocument.Open(stream, false);
        await Assert.That(doc.MainDocumentPart!.Document!.Body!.InnerText).IsEqualTo("Spilled!");
    }

    [Test]
    public async Task FlushAsync_PushesBufferedBytesViaWriteAsync()
    {
        using var stream = new MemoryStream();
        var tracker = new SyncAsyncTrackingStream(stream);

        await using var writer = new OpenXmlPackageWriter(tracker, leaveOpen: true);
        writer.AddRelationship(
            new("/word/document.xml", UriKind.Relative),
            "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument",
            "rId1");

        writer.WritePart(
            new("/word/document.xml", UriKind.Relative),
            "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml",
            new Document(new Body(new Paragraph(new Run(new Text("First!"))))));

        var asyncBefore = tracker.AsyncWriteCalls;
        await writer.FlushAsync();
        var asyncAfter = tracker.AsyncWriteCalls;

        await Assert.That(asyncAfter).IsGreaterThan(asyncBefore).Because("FlushAsync should push at least one async write to the target");
    }

    [Test]
    public async Task FlushAsync_EmptyBuffer_IsNoop()
    {
        using var stream = new MemoryStream();
        var tracker = new SyncAsyncTrackingStream(stream);

        await using var writer = new OpenXmlPackageWriter(tracker, leaveOpen: true);
        // Nothing has been written yet — buffer is empty.

        var beforeSync = tracker.SyncWriteCalls;
        var beforeAsync = tracker.AsyncWriteCalls;

        await writer.FlushAsync();

        using (Assert.Multiple())
        {
            await Assert.That(tracker.SyncWriteCalls).IsEqualTo(beforeSync);
            await Assert.That(tracker.AsyncWriteCalls).IsEqualTo(beforeAsync);
        }
    }

    [Test]
    public async Task FlushAsync_Unbuffered_IsNoop()
    {
        using var stream = new MemoryStream();
        var tracker = new SyncAsyncTrackingStream(stream);

        await using var writer = new OpenXmlPackageWriter(tracker, leaveOpen: true, bufferSize: 0);
        writer.AddRelationship(
            new("/word/document.xml", UriKind.Relative),
            "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument",
            "rId1");

        writer.WritePart(
            new("/word/document.xml", UriKind.Relative),
            "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml",
            new Document(new Body()));

        var beforeAsync = tracker.AsyncWriteCalls;
        await writer.FlushAsync();

        await Assert.That(tracker.AsyncWriteCalls).IsEqualTo(beforeAsync).Because("FlushAsync with bufferSize: 0 must be a no-op — nothing to flush");
    }

    [Test]
    public async Task FlushAsync_BetweenParts_PackageStillRoundTrips()
    {
        using var stream = new MemoryStream();

        await using (var writer = new OpenXmlPackageWriter(stream, leaveOpen: true))
        {
            writer.AddRelationship(
                new("/word/document.xml", UriKind.Relative),
                "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument",
                "rId1");

            writer.WritePart(
                new("/word/document.xml", UriKind.Relative),
                "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml",
                new Document(new Body(new Paragraph(new Run(new Text("Flushed between!"))))),
                [
                    new(
                        new("styles.xml", UriKind.Relative),
                        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles",
                        id: "rId1"),
                ]);

            await writer.FlushAsync();

            writer.WritePart(
                new("/word/styles.xml", UriKind.Relative),
                "application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml",
                new Styles());
        }

        stream.Position = 0;
        using var doc = WordprocessingDocument.Open(stream, false);
        await Assert.That(doc.MainDocumentPart!.Document!.Body!.InnerText).IsEqualTo("Flushed between!");
        await Assert.That(doc.MainDocumentPart.GetPartsOfType<StyleDefinitionsPart>()).IsNotEmpty();
    }

    [Test]
    public async Task DisposeAsync_LeaveOpen_DoesNotDisposeUnderlying()
    {
        using var stream = new MemoryStream();
        var tracker = new SyncAsyncTrackingStream(stream);

        await using (var writer = new OpenXmlPackageWriter(tracker, leaveOpen: true))
        {
            writer.AddRelationship(
                new("/word/document.xml", UriKind.Relative),
                "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument",
                "rId1");

            writer.WritePart(
                new("/word/document.xml", UriKind.Relative),
                "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml",
                new Document(new Body()));
        }

        // Must still be writable after async dispose.
        await Assert.That(() => stream.WriteByte(0)).ThrowsNothing();
    }

    [Test]
    public async Task DisposeAsync_FinalizesPackage()
    {
        using var stream = new MemoryStream();

        await using (var writer = new OpenXmlPackageWriter(stream, leaveOpen: true))
        {
            writer.AddRelationship(
                new("/word/document.xml", UriKind.Relative),
                "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument",
                "rId1");

            writer.WritePart(
                new("/word/document.xml", UriKind.Relative),
                "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml",
                new Document(new Body()));
        }

        stream.Position = 0;

        using var doc = WordprocessingDocument.Open(stream, false);
        await Assert.That(doc.MainDocumentPart).IsNotNull();

        stream.Position = 0;

        await Verify(stream, extension: "docx")
            .Snapshot("{}");
    }
}
