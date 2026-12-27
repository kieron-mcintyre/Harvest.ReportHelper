using System.Collections.Generic;

namespace Harvest.ReportHelper;

public static class HarvestConstants
{
    public static class Columns
    {
        public const string Date = "Date";
        public const string Client = "Client";
        public const string Project = "Project";
        public const string ProjectCode = "Project Code";
        public const string Task = "Task";
        public const string Notes = "Notes";
        public const string Hours = "Hours";
        public const string HoursRounded = "Hours Rounded";
        public const string Billable = "Billable";
        public const string Invoiced = "Invoiced";
        public const string FirstName = "First Name";
        public const string LastName = "Last Name";
        public const string Roles = "Roles";
        public const string Employee = "Employee";
        public const string BillableRate = "Billable Rate";
        public const string BillableAmount = "Billable Amount";
        public const string CostRate = "Cost Rate";
        public const string CostAmount = "Cost Amount";
        public const string Currency = "Currency";
        public const string ExternalReferenceUrl = "External Reference URL";
        
        public static readonly IList<string> All = new List<string>
        {
            Date,
            Client,
            Project, 
            ProjectCode,
            Task,
            Notes, 
            Hours,
            HoursRounded,
            Billable,
            Invoiced,
            FirstName,
            LastName,
            Roles,
            Employee,
            BillableRate,
            BillableAmount,
            CostRate,
            CostAmount,
            Currency,
            ExternalReferenceUrl
        };
    }
}