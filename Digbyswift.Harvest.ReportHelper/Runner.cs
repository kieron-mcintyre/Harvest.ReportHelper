using System;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Text.RegularExpressions;
using System.Threading.Tasks;
using OfficeOpenXml;
using OfficeOpenXml.Style;

namespace Harvest.ReportHelper;

public partial class Runner
{
    [GeneratedRegex("^(?<prefix>[A-Z]{2})[A-Z]{1,}-")]
    private static partial Regex CodeRefRegex();

    [GeneratedRegex("^\\d+(\\.(25|5|75))?$")]
    private static partial Regex HoursRegex();
    
    private static readonly List<ColumnConfig> ColumnConfigs =
    [
        new() { Name = "Date" },
        new() { Name = "Client", VisibleToClient = false, Width = 20 },
        new() { Name = "Project", Width = 30 },
        new() { Name = "Project Code" },
        new() { Name = "Task", Width = 30 },
        new() { Name = "Notes", Width = 50 },
        new() { Name = "Hours", VisibleToClient = false },
        new() { Name = "Hours Rounded", NameForClient = "Hours", Width = 10 },
        new() { Name = "Billable?" },
        new() { Name = "Invoiced?", VisibleToClient = false },
        new() { Name = "First Name" },
        new() { Name = "Last Name" },
        new() { Name = "Employee Id", VisibleToClient = false },
        new() { Name = "Roles", VisibleToClient = false },
        new() { Name = "Teams", VisibleToClient = false },
        new() { Name = "Employee?", VisibleToClient = false },
        new() { Name = "Billable Rate", NameForClient = "Rate (£)", Width = 10 },
        new() { Name = "Billable Amount", NameForClient = "Billable Amount (£)" },
        new() { Name = "Cost Rate", VisibleToClient = false },
        new() { Name = "Cost Amount", VisibleToClient = false },
        new() { Name = "Currency", VisibleToClient = false },
        new() { Name = "External Reference URL", VisibleToClient = false }
    ];
    
    private FileInfo? _currentFileInfo;

    public Runner()
    {
        ExcelPackage.LicenseContext = LicenseContext.NonCommercial;
    }
    
    public static async Task<int> GetOptionAsync()
    {
        await Console.Out.WriteLineAsync("");
        await Console.Out.WriteLineAsync("Choose: ");
        await Console.Out.WriteLineAsync("1) Check for issues");
        await Console.Out.WriteLineAsync("2) Clean");
        await Console.Out.WriteLineAsync("3) Clean & split");
        
        var optionValue = Console.ReadLine();
        
        return Int32.TryParse(optionValue, out var option) ? option : 0;
    }
        
    public async Task<bool> TryGetFileNameAsync()
    {
        if (_currentFileInfo != null)
        {
            await Console.Out.WriteLineAsync("Use current file? [Y]/n");
            if ((Console.ReadLine()?.ToUpper() ?? "Y") != "N")
            {
                return true;
            }
        }
        
        await Console.Out.WriteAsync("Enter source file name: ");
        var fileReference = Console.ReadLine();

        if (String.IsNullOrWhiteSpace(fileReference))
            return false;
        
        FileInfo? file;
        
        if (fileReference.Contains(@":\"))
        {
            file = new FileInfo(fileReference.Trim('"'));
        }
        else
        {
            var shortenedPath = Path.Combine("%USERPROFILE%\\Downloads", fileReference);
            file = new FileInfo(Environment.ExpandEnvironmentVariables(shortenedPath));
        }

        if (!file.Exists)
        {
            await Console.Out.WriteLineAsync("File doesn't exist");
            return false;
        }

        _currentFileInfo = file;
        return true;
    }

    public async Task RunCheckAsync()
    {
        try
        {
            var codeRefRegex = CodeRefRegex();
            var hoursRegex = HoursRegex();
            
            var rowsWithIssues = new Collection<int>();
            
            using (var package = new ExcelPackage(_currentFileInfo))
            {
                var sheet = package.Workbook.Worksheets[0];

                var projectCodeColumn = HarvestConstants.Columns.All.IndexOf(HarvestConstants.Columns.ProjectCode) + 1;
                var notesColumn = HarvestConstants.Columns.All.IndexOf(HarvestConstants.Columns.Notes) + 1;
                var hoursColumn = HarvestConstants.Columns.All.IndexOf(HarvestConstants.Columns.Hours) + 1;

                for (var row = 2; row < sheet.Rows.EndRow; row++)
                {
                    var projectCodeValue = sheet.Cells[row, projectCodeColumn].Value?.ToString();
                    if (projectCodeValue == null)
                        break;
                    
                    var notesValue = sheet.Cells[row, notesColumn].Value?.ToString();
                    if (!String.IsNullOrWhiteSpace(notesValue) && codeRefRegex.IsMatch(notesValue))
                    {
                        var notesCodePrefix = codeRefRegex.Match(notesValue).Groups["prefix"].Value;
                        if (!projectCodeValue.StartsWith(notesCodePrefix))
                        {
                            rowsWithIssues.Add(row);
                            sheet.Row(row).Style.Font.Bold = true;
                            sheet.Cells[row, notesColumn].Style.Font.Color.SetColor(Color.Crimson);
                            sheet.Cells[row, notesColumn].Style.Fill.PatternType = ExcelFillStyle.Solid;
                            sheet.Cells[row, notesColumn].Style.Fill.BackgroundColor.SetColor(Color.MistyRose);
                        }
                    }

                    var hoursValue = sheet.Cells[row, hoursColumn].Value?.ToString();
                    if (!String.IsNullOrWhiteSpace(hoursValue) && !hoursRegex.IsMatch(hoursValue))
                    {
                        rowsWithIssues.Add(row);
                        sheet.Row(row).Style.Font.Bold = true;
                        sheet.Cells[row, hoursColumn].Style.Font.Color.SetColor(Color.Crimson);
                        sheet.Cells[row, hoursColumn].Style.Fill.PatternType = ExcelFillStyle.Solid;
                        sheet.Cells[row, hoursColumn].Style.Fill.BackgroundColor.SetColor(Color.MistyRose);
                    }
                }

                if (rowsWithIssues.Any())
                {
                    sheet.Column(notesColumn).Width = 70;

                    await package.SaveAsync();
                    await Console.Out.WriteLineAsync($"Checked with {rowsWithIssues.Count} issues");
                }
                else
                {
                    await Console.Out.WriteLineAsync("Checked with no issues");
                }
            }
        }
        catch (Exception ex)
        {
            await Console.Out.WriteLineAsync(ex.Message);
            Console.ReadLine();
        }
    }

    public async Task RunCleanAsync(bool deleteClientColumn = true, bool allowPrefix = true)
    {
        string? prefix = null;
        if (allowPrefix)
        {
            await Console.Out.WriteAsync("Enter prefix (optional): ");
            prefix = Console.ReadLine();
        }

        using (var package = new ExcelPackage(_currentFileInfo))
        {
            var sheet = package.Workbook.Worksheets[0];
            // if (sheet.Cells[1, 7].Value?.ToString() != "Hours")
            // {
            //     await Console.Out.WriteLineAsync("Unable to clean - Columns do not match expected positions");
            //     return;
            // }

            // --------------
            // Delete columns
            // --------------
            foreach (var entry in ColumnConfigs.Where(x => !x.VisibleToClient))
            {
                // Override the deletion of the Client column
                if (!deleteClientColumn && entry.Name == "Client")
                    continue;
                
                for (var i = 1; i < ColumnConfigs.Count; i++)
                {
                    if (sheet.Cells[1, i].Value?.ToString() == entry.Name)
                    {
                        sheet.DeleteColumn(i);
                    }
                }
            }
            
            // --------------
            // Resize columns
            // --------------
            foreach (var entry in ColumnConfigs.Where(x => x.Width > 0))
            {
                for (var i = 1; i < ColumnConfigs.Count; i++)
                {
                    if (sheet.Cells[1, i].Value?.ToString() == entry.Name)
                    {
                        sheet.Column(i).Width = entry.Width!.Value;
                    }
                }
            }

            // --------------
            // Rename columns
            // --------------
            foreach (var entry in ColumnConfigs.Where(x => x.NameForClient != null))
            {
                for (var i = 1; i < ColumnConfigs.Count; i++)
                {
                    if (sheet.Cells[1, i].Value?.ToString() == entry.Name)
                    {
                        sheet.Cells[1, i].Value = entry.NameForClient;
                    }
                }
            }
            
            // --------------
            // Format columns
            // --------------
            sheet.Cells[1, 1, 1, sheet.Columns.EndColumn].Style.Font.Bold = true;
            for (var row = 2; row < sheet.Rows.EndRow; row++)
            {
                var projectCodeValue = sheet.Cells[row, 1].Value?.ToString();
                if (projectCodeValue == null)
                    break;

                if (!sheet.Row(row).Style.Fill.BackgroundColor.Auto || !sheet.Row(row).Style.Font.Color.Auto)
                {
                    sheet.Row(row).Style.Font.Bold = false;
                    sheet.Row(row).Style.Font.Color.SetAuto();
                    sheet.Row(row).Style.Fill.PatternType = ExcelFillStyle.None;
                }
            }
            
            // -------------------
            // Auto-filter columns
            // -------------------
            int column;
            for (column = 1; column < sheet.Columns.EndColumn; column++)
            {
                if (String.IsNullOrWhiteSpace(sheet.Cells[1, column].Value?.ToString()))
                    break;
            }
            
            sheet.Cells[1, 1, 1, column].AutoFilter = true;
            
            // ----------------
            // Save spreadsheet
            // ----------------
            var splitPos = _currentFileInfo!.Name.IndexOf("time_report", StringComparison.OrdinalIgnoreCase);
            var fileNameSuffix = _currentFileInfo.Name.Substring(splitPos);
            var cleanFileName = !String.IsNullOrWhiteSpace(prefix) ? $"{prefix.Trim()}_{fileNameSuffix}" : $"clean_{fileNameSuffix}";
            var cleanFilePath = Path.Combine(_currentFileInfo.DirectoryName!, cleanFileName);
            
            _currentFileInfo = new FileInfo(cleanFilePath);

            await Console.Out.WriteLineAsync($"Cleaned and output to {cleanFilePath}");
            await package.SaveAsAsync(cleanFilePath);
        }
    }

    public async Task<string[]> FindClientNamesAsync()
    {
        var clientNames = new List<string>();
        
        // -----------------
        // Find client names
        // -----------------
        using (var package = new ExcelPackage(_currentFileInfo))
        {
            var sheet = package.Workbook.Worksheets[0];

            var clientColumn = 0;
            for (var i = 1; i < sheet.Columns.EndColumn; i++)
            {
                if (sheet.Cells[1, i].Value?.ToString() == "Client")
                {
                    clientColumn = i;
                }
            }
            
            for (var row = 2; row < sheet.Rows.EndRow; row++)
            {
                var clientName = sheet.Cells[row, clientColumn].Value?.ToString();
                if (clientName == null)
                    break;
                
                if (!clientNames.Contains(clientName))
                {
                    clientNames.Add(clientName);
                }
            }
        }
        
        return clientNames.ToArray();
    }

    public async Task SplitForClientAsync(string targetClient)
    {
        if (_currentFileInfo == null)
            return;
        
        using (var package = new ExcelPackage(_currentFileInfo))
        {
            var sheet = package.Workbook.Worksheets[0];
            var rowsToDelete = new List<int>();
            
            for (var row = 2; row < sheet.Rows.EndRow; row++)
            {
                var rowClient = sheet.Cells[row, 2].Value?.ToString();
                if (rowClient == null)
                    break;
                
                if (rowClient == targetClient)
                    continue;

                rowsToDelete.Add(row);
            }

            rowsToDelete.Reverse();

            foreach (var row in rowsToDelete)
            {
                sheet.DeleteRow(row);   
            }
            
            int column;
            for (column = 1; column < sheet.Columns.EndColumn; column++)
            {
                if (String.IsNullOrWhiteSpace(sheet.Cells[1, column].Value?.ToString()))
                    break;
            }

            sheet.Cells[1, 1, 1, column].AutoFilter = true;
            sheet.DeleteColumn(2);

            var splitPos = _currentFileInfo.Name.IndexOf("time_report", StringComparison.OrdinalIgnoreCase);
            var fileNameSuffix = _currentFileInfo.Name.Substring(splitPos);
            var newFileName = $"{targetClient.ToLower().Trim().Replace(" ", "_")}_{fileNameSuffix}";

            var splitFilePath = Path.Combine(_currentFileInfo.DirectoryName!, newFileName);
            
            await package.SaveAsAsync(splitFilePath);
            await Console.Out.WriteLineAsync($"Split and output to {splitFilePath}");
        }
    }
}