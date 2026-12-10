// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using System.IO.Compression;
using System.Xml.Linq;
using Clippit.Core;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Presentation;
using DocumentFormat.OpenXml.Wordprocessing;

namespace Clippit.Tests.Common;

public class RelationshipValidatorTests : TestsBase
{
    private static readonly DirectoryInfo s_testFiles = new("../../../../TestFiles");

    // RV001: a clean DOCX should produce no errors
    [Test]
    public async Task RV001_CleanDocx_NoErrors()
    {
        using var doc = WordprocessingDocument.Open(Path.Combine(s_testFiles.FullName, "Blank-wml.docx"), false);

        var errors = RelationshipValidator.Validate(doc);

        await Assert.That(errors).IsEmpty();
        await Assert.That(RelationshipValidator.IsValid(doc)).IsTrue();
    }

    // RV002: a clean PPTX should produce no errors
    [Test]
    public async Task RV002_CleanPptx_NoErrors()
    {
        using var pres = PresentationDocument.Open(Path.Combine(s_testFiles.FullName, "PB001-Input1.pptx"), false);

        var errors = RelationshipValidator.Validate(pres);

        await Assert.That(errors).IsEmpty();
        await Assert.That(RelationshipValidator.IsValid(pres)).IsTrue();
    }

    // RV003: a DOCX with a dangling r:id should be detected
    [Test]
    public async Task RV003_DanglingRelationshipId_DetectedInDocx()
    {
        using var ms = new MemoryStream();

        // Build a minimal DOCX with a drawing that references a non-existent image.
        using (var doc = WordprocessingDocument.Create(ms, WordprocessingDocumentType.Document, true))
        {
            var mainPart = doc.AddMainDocumentPart();
            mainPart.Document = new Document(
                new Body(
                    new Paragraph(
                        new Run(
                            new Drawing(
                                new DocumentFormat.OpenXml.Drawing.Wordprocessing.Inline(
                                    new DocumentFormat.OpenXml.Drawing.Wordprocessing.Extent
                                    {
                                        Cx = 1000000L,
                                        Cy = 1000000L,
                                    },
                                    new DocumentFormat.OpenXml.Drawing.Wordprocessing.DocProperties
                                    {
                                        Id = 1U,
                                        Name = "Image1",
                                    },
                                    new DocumentFormat.OpenXml.Drawing.Graphic(
                                        new DocumentFormat.OpenXml.Drawing.GraphicData(
                                            new DocumentFormat.OpenXml.Drawing.Pictures.Picture(
                                                new DocumentFormat.OpenXml.Drawing.Pictures.BlipFill(
                                                    new DocumentFormat.OpenXml.Drawing.Blip
                                                    {
                                                        // "rId999" is not registered on this part.
                                                        Embed = "rId999",
                                                    },
                                                    new DocumentFormat.OpenXml.Drawing.Stretch()
                                                ),
                                                new DocumentFormat.OpenXml.Drawing.Pictures.NonVisualPictureProperties(
                                                    new DocumentFormat.OpenXml.Drawing.Pictures.NonVisualDrawingProperties
                                                    {
                                                        Id = 0U,
                                                        Name = string.Empty,
                                                    },
                                                    new DocumentFormat.OpenXml.Drawing.Pictures.NonVisualPictureDrawingProperties()
                                                ),
                                                new DocumentFormat.OpenXml.Drawing.Pictures.ShapeProperties()
                                            )
                                        )
                                        {
                                            Uri = "http://schemas.openxmlformats.org/drawingml/2006/picture",
                                        }
                                    )
                                )
                                {
                                    DistanceFromTop = 0U,
                                    DistanceFromBottom = 0U,
                                    DistanceFromLeft = 0U,
                                    DistanceFromRight = 0U,
                                }
                            )
                        )
                    )
                )
            );
            mainPart.Document.Save();
        }

        ms.Position = 0;
        using var docRead = WordprocessingDocument.Open(ms, false);

        var errors = RelationshipValidator.Validate(docRead).ToList();

        await Assert.That(errors).Count().IsGreaterThan(0);
        await Assert.That(errors[0].RelationshipId).IsEqualTo("rId999");
        await Assert.That(RelationshipValidator.IsValid(docRead)).IsFalse();
    }

    // RV004: ArgumentNullException is thrown for null input
    [Test]
    public async Task RV004_NullPackage_ThrowsArgumentNullException()
    {
        await Assert.That(() => RelationshipValidator.Validate(null!)).Throws<ArgumentNullException>();
    }

    // RV005: a PPTX with a dangling r:id in a slide is detected
    [Test]
    public async Task RV005_DanglingRelationshipId_DetectedInPptx()
    {
        // Inject a dangling r:id into a copy of a test PPTX.
        var sourceBytes = File.ReadAllBytes(Path.Combine(s_testFiles.FullName, "PB001-Input1.pptx"));

        using var ms = new MemoryStream();
        ms.Write(sourceBytes);
        ms.Position = 0;

        InjectDanglingOleObjRelId(ms, "rId_dangling_test");
        ms.Position = 0;

        using var pres = PresentationDocument.Open(ms, false);

        var errors = RelationshipValidator.Validate(pres);

        // We expect at least one error for the injected dangling ID.
        await Assert.That(errors.Any(e => e.RelationshipId == "rId_dangling_test")).IsTrue();
        await Assert.That(RelationshipValidator.IsValid(pres)).IsFalse();
    }

    [Test]
    public async Task RV006_HyperlinkWithNullTarget_DetectedInPptx()
    {
        using var ms = CreatePptxWithRelationship("NULL", HyperlinkType, ["http://: https://example.com/path/"]);
        using var pres = PresentationDocument.Open(ms, false);

        var errors = RelationshipValidator.Validate(pres).ToList();

        await Assert.That(errors).Count().IsEqualTo(1);
        await Assert.That(errors[0].RelationshipId).IsEqualTo(NullLinkRelId);
        await Assert.That(errors[0].ElementName.LocalName).IsEqualTo("hlinkClick");
        await Assert.That(errors[0].PartUri.ToString()).IsEqualTo("/ppt/slides/slide1.xml");
        await Assert.That(errors[0].Description).Contains("'NULL'");
        await Assert.That(errors[0].Description).Contains("http://: https://example.com/path/");

        var result = Clippit.PowerPoint.PresentationValidator.Validate(pres);
        await Assert
            .That(
                result.Diagnostics.Any(d =>
                    d.Kind == OpenXmlValidationDiagnosticKinds.Relationship && d.RelationshipId == NullLinkRelId
                )
            )
            .IsTrue();
    }

    [Test]
    public async Task RV007_HyperlinkWithValidTarget_NoErrors()
    {
        using var ms = CreatePptxWithRelationship("https://example.com/path/", HyperlinkType, [null]);
        using var pres = PresentationDocument.Open(ms, false);

        await Assert.That(RelationshipValidator.Validate(pres)).IsEmpty();
    }

    [Test]
    public async Task RV008_UnreferencedNullTargetRelationship_Detected()
    {
        using var ms = CreatePptxWithRelationship("NULL", HyperlinkType, []);
        using var pres = PresentationDocument.Open(ms, false);

        var errors = RelationshipValidator.Validate(pres).ToList();

        await Assert.That(errors).Count().IsEqualTo(1);
        await Assert.That(errors[0].RelationshipId).IsEqualTo(NullLinkRelId);
        await Assert.That(errors[0].ElementName).IsEqualTo(s_pkgRelNs + "Relationship");
        await Assert.That(errors[0].AttributeName.LocalName).IsEqualTo("Target");
    }

    [Test]
    public async Task RV009_NullTargetReferencedTwice_EachReferenceDetected()
    {
        using var ms = CreatePptxWithRelationship("NULL", HyperlinkType, [null, "http://: https://example.com/2/"]);
        using var pres = PresentationDocument.Open(ms, false);

        var errors = RelationshipValidator.Validate(pres).ToList();

        await Assert.That(errors).Count().IsEqualTo(2);
        await Assert.That(errors.All(e => e.RelationshipId == NullLinkRelId)).IsTrue();
        await Assert.That(errors.Count(e => e.Description.Contains("http://: https://example.com/2/"))).IsEqualTo(1);
    }

    [Test]
    public async Task RV010_ExternalImageWithNullTarget_NoErrors()
    {
        using var ms = CreatePptxWithRelationship(
            "NULL",
            "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image",
            []
        );
        using var pres = PresentationDocument.Open(ms, false);

        await Assert.That(RelationshipValidator.Validate(pres)).IsEmpty();
    }

    private const string NullLinkRelId = "rIdNullLink";

    private const string HyperlinkType =
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink";

    private static readonly XNamespace s_pkgRelNs = "http://schemas.openxmlformats.org/package/2006/relationships";

    /// <summary>
    /// Adds an external relationship to slide 1 of a test deck, plus one <c>a:hlinkClick</c> that
    /// references it per item of <paramref name="invalidUrls"/>, each on its own shape.
    /// A non-null item becomes the <c>invalidUrl</c> attribute of its <c>a:hlinkClick</c>.
    /// </summary>
    private static MemoryStream CreatePptxWithRelationship(
        string target,
        string relationshipType,
        IReadOnlyList<string?> invalidUrls
    )
    {
        XNamespace aNs = "http://schemas.openxmlformats.org/drawingml/2006/main";
        XNamespace pNs = "http://schemas.openxmlformats.org/presentationml/2006/main";
        XNamespace rNs = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

        var ms = new MemoryStream();
        ms.Write(File.ReadAllBytes(Path.Combine(s_testFiles.FullName, "PB001-Input1.pptx")));
        ms.Position = 0;

        using (var zip = new ZipArchive(ms, ZipArchiveMode.Update, leaveOpen: true))
        {
            UpdateXmlEntry(zip, "ppt/slides/_rels/slide1.xml.rels", rels =>
                rels.Root!.Add(
                    new XElement(
                        s_pkgRelNs + "Relationship",
                        new XAttribute("Id", NullLinkRelId),
                        new XAttribute("Type", relationshipType),
                        new XAttribute("Target", target),
                        new XAttribute("TargetMode", "External")
                    )
                )
            );

            if (invalidUrls.Count > 0)
            {
                UpdateXmlEntry(zip, "ppt/slides/slide1.xml", slide =>
                {
                    var shapes = slide.Descendants(pNs + "sp").Select(sp => sp.Descendants(pNs + "cNvPr").First());
                    foreach (var (cNvPr, invalidUrl) in shapes.Zip(invalidUrls))
                    {
                        var hlinkClick = new XElement(aNs + "hlinkClick", new XAttribute(rNs + "id", NullLinkRelId));
                        if (invalidUrl is not null)
                        {
                            hlinkClick.Add(new XAttribute("invalidUrl", invalidUrl));
                        }

                        cNvPr.AddFirst(hlinkClick);
                    }
                });
            }
        }

        ms.Position = 0;
        return ms;
    }

    private static void UpdateXmlEntry(ZipArchive zip, string entryName, Action<XDocument> update)
    {
        var entry = zip.GetEntry(entryName) ?? throw new InvalidOperationException($"Missing entry '{entryName}'.");

        XDocument xDoc;
        using (var s = entry.Open())
        {
            xDoc = XDocument.Load(s);
        }

        update(xDoc);

        entry.Delete();
        using var writer = zip.CreateEntry(entryName).Open();
        xDoc.Save(writer);
    }

    /// <summary>
    /// Inserts a <c>p:oleObj r:id="<paramref name="danglingId"/>"</c> element into the
    /// first slide's relationship XML to simulate a dangling relationship reference.
    /// </summary>
    private static void InjectDanglingOleObjRelId(Stream pptxStream, string danglingId)
    {
        XNamespace pNs = "http://schemas.openxmlformats.org/presentationml/2006/main";
        XNamespace rNs = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

        using var zip = new ZipArchive(pptxStream, ZipArchiveMode.Update, leaveOpen: true);

        // Find the first slide entry.
        var slideEntry = zip.Entries.FirstOrDefault(e =>
            e.FullName.StartsWith("ppt/slides/slide", StringComparison.Ordinal)
            && e.FullName.EndsWith(".xml", StringComparison.Ordinal)
        );

        if (slideEntry is null)
            return;

        XDocument xDoc;
        using (var s = slideEntry.Open())
            xDoc = XDocument.Load(s);

        // Append a <p:oleObj r:id="danglingId"> to the <p:spTree> if it exists,
        // otherwise to the document root.
        var spTree = xDoc.Descendants(pNs + "spTree").FirstOrDefault();
        var target = spTree ?? xDoc.Root;
        target?.Add(new XElement(pNs + "oleObj", new XAttribute(rNs + "id", danglingId)));

        // Replace the entry with the modified XML.
        var fullName = slideEntry.FullName;
        slideEntry.Delete();
        var newEntry = zip.CreateEntry(fullName);
        using var writer = new System.IO.StreamWriter(newEntry.Open());
        using var xmlWriter = System.Xml.XmlWriter.Create(writer);
        xDoc.WriteTo(xmlWriter);
    }
}
