using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;

namespace WordKey.Engine.Verification;

/// <summary>Thin wrapper around the Open XML SDK structural validator.</summary>
internal static class OpenXmlCheck
{
    public static List<string> Collect(string path)
    {
        var results = new List<string>();
        using var document = WordprocessingDocument.Open(path, false);
        var validator = new OpenXmlValidator(FileFormatVersions.Microsoft365);
        foreach (var error in validator.Validate(document))
        {
            var part = error.Part?.Uri.ToString() ?? string.Empty;
            var xpath = error.Path?.XPath ?? string.Empty;
            results.Add($"{error.ErrorType}|{part}|{xpath}|{error.Description}");
        }
        results.Sort(StringComparer.Ordinal);
        return results;
    }
}
