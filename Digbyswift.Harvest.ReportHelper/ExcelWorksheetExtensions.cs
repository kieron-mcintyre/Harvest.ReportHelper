using System;
using System.Collections.Generic;
using System.Drawing;
using System.Linq;
using OfficeOpenXml;
using OfficeOpenXml.Style;

namespace Harvest.ReportHelper;

public static class ExcelWorksheetExtensions
{
    public static void SetAutoFilters(this ExcelWorksheet sheet)
    {
        int column;
        for (column = 1; column < sheet.Columns.EndColumn; column++)
        {
            if (String.IsNullOrWhiteSpace(sheet.Cells[1, column].Value?.ToString()))
                break;
        }

        sheet.Cells[1, 1, 1, column].AutoFilter = true;
    }

    public static void DeleteRows(this ExcelWorksheet sheet, IEnumerable<int> rowsToDelete)
    {
        var reversedRowsToDelete = rowsToDelete.Reverse();

        foreach (var row in reversedRowsToDelete)
        {
            sheet.DeleteRow(row);   
        }
    }

    public static int RowCount(this ExcelWorksheet sheet, int testColumn = 1)
    {
        int row;
        for (row = 1; row < sheet.Rows.EndRow; row++)
        {
            var columnValue = sheet.Cells[row, testColumn].Value?.ToString();
            if (String.IsNullOrWhiteSpace(columnValue))
                break;
        }

        return row;
    }
    
    public static int ColumnCount(this ExcelWorksheet sheet)
    {
        int column;
        for (column = 1; column < sheet.Columns.EndColumn; column++)
        {
            if (String.IsNullOrWhiteSpace(sheet.Cells[1, column].Value?.ToString()))
                break;
        }

        return column;
    }

    public static void HighlightRow(this ExcelWorksheet sheet, int row, int column)
    {
        sheet.Row(row).Style.Font.Bold = true;
        sheet.Cells[row, column].Style.Font.Color.SetColor(Color.Crimson);
        sheet.Cells[row, column].Style.Fill.PatternType = ExcelFillStyle.Solid;
        sheet.Cells[row, column].Style.Fill.BackgroundColor.SetColor(Color.MistyRose);
    }

}