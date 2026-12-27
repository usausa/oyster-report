namespace OysterReport;

using OysterReport.Internal;

public sealed class TemplateRowRange
{
    private readonly ReportSheet sheet;

    public int StartRow { get; private set; }

    public int EndRow { get; private set; }

    public int RowCount => EndRow - StartRow + 1;

    //--------------------------------------------------------------------------------
    // Constructor
    //--------------------------------------------------------------------------------

    internal TemplateRowRange(ReportSheet sheet, int startRow, int endRow)
    {
        this.sheet = sheet;
        StartRow = startRow;
        EndRow = endRow;
    }

    //--------------------------------------------------------------------------------
    // Edit
    //--------------------------------------------------------------------------------

    public TemplateRowRange InsertCopyBelow()
    {
        return InsertCopyAfter(this);
    }

    public TemplateRowRange InsertCopyAfter(TemplateRowRange afterRange)
    {
        var newStartRow = afterRange.EndRow + 1;
        var rowCount = RowCount;

        sheet.InsertCopiedRowsAt(newStartRow, StartRow, EndRow);

        if (newStartRow <= StartRow)
        {
            StartRow += rowCount;
            EndRow += rowCount;
        }

        return new TemplateRowRange(sheet, newStartRow, newStartRow + rowCount - 1);
    }

    public void Delete()
    {
        sheet.DeleteRows(StartRow, EndRow);
    }

    public int ReplacePlaceholder(string markerName, string value)
    {
        var placeholder = "{{" + markerName + "}}";
        var count = 0;

        foreach (var cell in sheet.CellsInStorageOrder)
        {
            if ((cell.Row < StartRow) || (cell.Row > EndRow))
            {
                continue;
            }

            var text = cell.DisplayText;
            if (text.Contains(placeholder, StringComparison.Ordinal))
            {
                var replaced = text.Replace(placeholder, value, StringComparison.Ordinal);
                TemplateSheet.SetCellText(cell, replaced);
                count++;
            }
        }

        return count;
    }

    public int ReplacePlaceholders(IReadOnlyDictionary<string, string?> values)
    {
        return PlaceholderReplacer.ReplaceInRows(sheet, StartRow, EndRow, values);
    }

    public int ReplacePlaceholders(IEnumerable<IReadOnlyDictionary<string, string?>> rows)
    {
        return PlaceholderReplacer.ReplaceSequentially(sheet, StartRow, EndRow, rows);
    }

    public int ReplacePlaceholderWithImage(string markerName, ReadOnlyMemory<byte> imageBytes, ReportImageFit fit = ReportImageFit.Contain)
    {
        return PlaceholderReplacer.ReplaceWithImageInRows(sheet, StartRow, EndRow, markerName, imageBytes, fit);
    }
}
