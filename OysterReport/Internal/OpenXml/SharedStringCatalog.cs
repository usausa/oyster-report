namespace OysterReport.Internal.OpenXml;

using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;

internal readonly record struct SharedString(string Text, ReportFont? Font, bool IsRichText);

internal static class SharedStringCatalog
{
    public static SharedString[] Load(SharedStringTablePart? part, StyleCatalog styles)
    {
        if (part is null)
        {
            return [];
        }

        var list = new List<SharedString>();
        using var reader = OpenXmlReader.Create(part);

        while (reader.Read())
        {
            if (!reader.IsStartElement || (reader.ElementType != typeof(SharedStringItem)))
            {
                continue;
            }

            var item = (SharedStringItem)reader.LoadCurrentElement()!;
            list.Add(new SharedString(OpenXmlText.Extract(item), styles.ResolveRunFont(item), StyleCatalog.HasRunFormat(item)));
        }

        return [.. list];
    }
}
