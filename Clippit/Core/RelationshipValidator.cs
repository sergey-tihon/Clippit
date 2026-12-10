// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using System.Xml;
using System.Xml.Linq;
using DocumentFormat.OpenXml.Packaging;

namespace Clippit.Core;

/// <summary>
/// Describes a single relationship validation error found in an OpenXml package.
/// </summary>
/// <param name="PartUri">URI of the part that owns the problematic relationship attribute.</param>
/// <param name="ElementName">
/// XML element name that carries the problematic relationship ID, or the <c>Relationship</c> element
/// of the part's relationships when no markup references it.
/// </param>
/// <param name="AttributeName">XML attribute name that holds the relationship ID.</param>
/// <param name="RelationshipId">The relationship ID that is not registered or has an invalid target.</param>
/// <param name="Description">Human-readable description of the problem.</param>
/// <param name="Kind">Stable diagnostic kind used when converting this error to a validation diagnostic.</param>
public sealed record RelationshipValidationError(
    Uri PartUri,
    XName ElementName,
    XName AttributeName,
    string RelationshipId,
    string Description,
    string Kind = OpenXmlValidationDiagnosticKinds.Relationship
);

/// <summary>
/// Validates that every relationship ID referenced inside XML markup can be resolved
/// to an actual relationship registered on that part, and that no hyperlink relationship
/// has the <c>NULL</c> placeholder target.
/// </summary>
/// <remarks>
/// <para>
/// The built-in <see cref="DocumentFormat.OpenXml.Validation.OpenXmlValidator"/> checks
/// element-level schema conformance but does not detect <em>dangling</em> relationship
/// references — attributes such as <c>r:id</c>, <c>r:embed</c>, or <c>r:link</c> whose
/// value does not correspond to any relationship registered with the part.
/// </para>
/// <para>
/// A dangling reference causes a <see cref="KeyNotFoundException"/> at runtime when code
/// tries to resolve it (e.g. during slide copying or publishing). Running this validator
/// before such operations lets callers detect the problem early and skip or repair the
/// affected element instead of crashing.
/// </para>
/// </remarks>
public static class RelationshipValidator
{
    /// <summary>
    /// The hyperlink relationship target that Office writes when it cannot save a link address.
    /// Office keeps the address in the <c>invalidUrl</c> attribute of the hyperlink element.
    /// This is observed Office output; the Open XML specifications do not describe it.
    /// </summary>
    private const string NullTarget = "NULL";

    private const string NullTargetExplanation =
        "Office writes this placeholder when it cannot save a hyperlink address. "
        + "Such a link can prevent SharePoint Online from writing library column values into the file; "
        + "remove or replace the hyperlink.";

    private static readonly XName s_packageRelationshipName =
        (XNamespace)"http://schemas.openxmlformats.org/package/2006/relationships" + "Relationship";

    /// <summary>
    /// XML attribute names that carry relationship IDs in OpenXml markup
    /// (namespace <c>http://schemas.openxmlformats.org/officeDocument/2006/relationships</c>).
    /// </summary>
    private static readonly XName[] s_relationshipAttributeNames =
    [
        R.embed,
        R.link,
        R.id,
        R.cs,
        R.dm,
        R.lo,
        R.qs,
        R.href,
        R.pict,
        R.blip,
    ];

    /// <summary>
    /// Validates that every relationship attribute value in every XML part of the
    /// given package resolves to a registered relationship on that part, and that no
    /// hyperlink relationship of an XML part has the <c>NULL</c> placeholder target.
    /// </summary>
    /// <param name="package">The package to validate.</param>
    /// <returns>
    /// A list of <see cref="RelationshipValidationError"/> items describing each
    /// unresolvable relationship reference and each <c>NULL</c> hyperlink target;
    /// empty when the package is clean.
    /// </returns>
    /// <example>
    /// <code>
    /// using var doc = PresentationDocument.Open("deck.pptx", false);
    /// var errors = RelationshipValidator.Validate(doc);
    /// foreach (var e in errors)
    ///     Console.WriteLine(e.Description);
    /// </code>
    /// </example>
    public static IEnumerable<RelationshipValidationError> Validate(OpenXmlPackage package)
    {
        ArgumentNullException.ThrowIfNull(package);

        var errors = new List<RelationshipValidationError>();

        foreach (var part in package.GetAllParts())
        {
            // Only XML parts carry markup with relationship attributes.
            if (!part.ContentType.EndsWith("xml", StringComparison.OrdinalIgnoreCase))
                continue;

            XDocument xDoc;
            try
            {
                using var stream = part.GetStream(FileMode.Open, FileAccess.Read);
                xDoc = XDocument.Load(stream);
            }
            catch (XmlException ex)
            {
                errors.Add(
                    new RelationshipValidationError(
                        part.Uri,
                        XName.Get("part"),
                        XName.Get("xml"),
                        string.Empty,
                        $"Part '{part.Uri}' contains malformed XML: {ex.Message}",
                        OpenXmlValidationDiagnosticKinds.Package
                    )
                );
                continue;
            }

            // Build a set of all relationship IDs registered on this part.
            var registeredIds = BuildRegisteredRelationshipIds(part);
            var nullTargetIds = BuildNullTargetRelationshipIds(part);
            var referencedNullTargetIds = new HashSet<string>(StringComparer.Ordinal);

            foreach (var element in xDoc.Descendants())
            {
                foreach (var attrName in s_relationshipAttributeNames)
                {
                    var attr = element.Attribute(attrName);
                    if (attr is null || string.IsNullOrEmpty(attr.Value))
                        continue;

                    if (!registeredIds.Contains(attr.Value))
                    {
                        errors.Add(
                            new RelationshipValidationError(
                                part.Uri,
                                element.Name,
                                attrName,
                                attr.Value,
                                $"Part '{part.Uri}': element '{element.Name.LocalName}' attribute '{attrName.LocalName}' references relationship ID '{attr.Value}' which is not registered on this part."
                            )
                        );
                    }
                    else if (nullTargetIds.Contains(attr.Value))
                    {
                        referencedNullTargetIds.Add(attr.Value);
                        errors.Add(CreateNullTargetReferenceError(part.Uri, element, attrName, attr.Value));
                    }
                }
            }

            foreach (var id in nullTargetIds.Except(referencedNullTargetIds))
            {
                errors.Add(
                    new RelationshipValidationError(
                        part.Uri,
                        s_packageRelationshipName,
                        XName.Get("Target"),
                        id,
                        $"Part '{part.Uri}': hyperlink relationship ID '{id}' has the placeholder target "
                            + $"'{NullTarget}'. {NullTargetExplanation}"
                    )
                );
            }
        }

        return errors;
    }

    /// <summary>
    /// Returns <see langword="true"/> when <see cref="Validate"/> finds no errors.
    /// </summary>
    /// <param name="package">The package to validate.</param>
    /// <returns>
    /// <see langword="true"/> if every relationship attribute value in every XML part resolves
    /// to a registered relationship and no hyperlink relationship has the <c>NULL</c> placeholder
    /// target; otherwise <see langword="false"/>.
    /// </returns>
    /// <example>
    /// <code>
    /// using var doc = WordprocessingDocument.Open("document.docx", false);
    /// if (!RelationshipValidator.IsValid(doc))
    ///     throw new InvalidOperationException("Document contains dangling relationship references.");
    /// </code>
    /// </example>
    public static bool IsValid(OpenXmlPackage package) => !Validate(package).Any();

    private static RelationshipValidationError CreateNullTargetReferenceError(
        Uri partUri,
        XElement element,
        XName attrName,
        string relationshipId
    )
    {
        var invalidUrl = (string?)element.Attribute(NoNamespace.invalidUrl);
        var invalidUrlText = string.IsNullOrEmpty(invalidUrl)
            ? string.Empty
            : $" The address that could not be saved is '{invalidUrl}'.";

        return new RelationshipValidationError(
            partUri,
            element.Name,
            attrName,
            relationshipId,
            $"Part '{partUri}': element '{element.Name.LocalName}' attribute '{attrName.LocalName}' "
                + $"references hyperlink relationship ID '{relationshipId}' whose target is the placeholder "
                + $"'{NullTarget}'.{invalidUrlText} {NullTargetExplanation}"
        );
    }

    private static HashSet<string> BuildNullTargetRelationshipIds(OpenXmlPart part) =>
        part
            .HyperlinkRelationships.Where(rel => rel.Uri.OriginalString == NullTarget)
            .Select(rel => rel.Id)
            .ToHashSet(StringComparer.Ordinal);

    private static HashSet<string> BuildRegisteredRelationshipIds(OpenXmlPart part)
    {
        var ids = new HashSet<string>(StringComparer.Ordinal);

        foreach (var pair in part.Parts)
            ids.Add(pair.RelationshipId);

        foreach (var rel in part.ExternalRelationships)
            ids.Add(rel.Id);

        foreach (var rel in part.HyperlinkRelationships)
            ids.Add(rel.Id);

        foreach (var rel in part.DataPartReferenceRelationships)
            ids.Add(rel.Id);

        return ids;
    }
}
