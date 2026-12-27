namespace Harvest.ReportHelper;

public class ColumnConfig
{
    public string? Name { get; set; }
    public string? NameForClient { get; set; }
    public bool VisibleToClient { get; set; } = true;
    public int? Width { get; set; }
}