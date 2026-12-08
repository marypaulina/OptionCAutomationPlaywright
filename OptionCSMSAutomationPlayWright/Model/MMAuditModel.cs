namespace OptionCSMSAutomationPlayWright.Model
{
    //The reason for creating these model classes(DashboardAmount and ACutisDashboardAmount) is to structure and manage financial data efficiently within automation framework.
    //Instead of managing multiple separate variables, these classes group related financial attributes together, making the data easier to handle, access, and manipulate.
    //Following OOP principles, these classes act as blueprints for creating objects that hold transaction data.
    //If multiple parts of your project need to store or process financial data, you can reuse these classes instead of redefining the same properties everywhere.
    // Dashboard Amounts Model
    public class DashboardAmount
    {
        public decimal? CCTotalAmount { get; set; }
        public decimal? eCheckTotalAmount { get; set; }
        public string TotalAmount { get; set; } = string.Empty;
    }


    // ACutis Dashboard Amounts Model
    public class ACutisDashboardAmount
    {
        public decimal ccAmount { get; set; }
        public decimal ccCount { get; set; }
        public decimal ccServiceFeeAmount { get; set; }
        public decimal ccServiceFeeCount { get; set; }
        public decimal eCheckAmount { get; set; }
        public decimal eCheckCount { get; set; }
        public decimal eCheckServiceFeeAmount { get; set; }
        public decimal eCheckServiceFeeCount { get; set; }
        public decimal TotalAmount { get; set; }
    }

    // Report Model
    public class Report
    {
        public string Report911 { get; set; } = string.Empty;
        public string Report901 { get; set; } = string.Empty;
        public string Report901LastDay { get; set; } = string.Empty;
        /// <summary>1.5% service fee on the last day's New/Processing 901 rows, rounded per transaction (as the Acutis report does).</summary>
        public string Report901LastDayFee { get; set; } = string.Empty;
        public string Report904 { get; set; } = string.Empty;
        public string Report902 { get; set; } = string.Empty;
        public string Report905 { get; set; } = string.Empty;
        public string ServiceFeeAmount { get; set; } = string.Empty;
        public string AccountStatus { get; set; } = string.Empty;
        public string TotalPrimaryAccount { get; set; } = string.Empty;
        public string TotalAccountCreated { get; set; } = string.Empty;
        public string CreditCardCount { get; set; } = string.Empty;
        public string ECheckCount { get; set; } = string.Empty;
        public string CreditCardCountLastDay { get; set; } = string.Empty;
        public string ECheckCountLastDay { get; set; } = string.Empty;
        public List<Row901> Report901Rows { get; set; } = new();
        public List<string> CreatedLast24Details { get; set; } = new();
        public string AcctsActivatedLast24Hours { get; set; } = string.Empty;
        public string CompareResults { get; set; } = string.Empty;
    }

    // Report Data Model
    public class ReportData
    {
        public string ReportValue { get; set; } = string.Empty;
        /// <summary>Report 901 only: New/Processing amount restricted to the last day (Friday to Sunday on a Monday).</summary>
        public string LastDayValue { get; set; } = "0";
        public string LastDayFee { get; set; } = "0";
        public List<Row901> LastDayRows { get; set; } = new();
        public string ComparedResult { get; set; } = string.Empty;
    }

    // One row of the 901 report for the last day (used to explain a Service Fee gap).
    public class Row901
    {
        public string DateText { get; set; } = string.Empty;
        public decimal Amount { get; set; }
        public string Status { get; set; } = string.Empty;
        /// <summary>New/Processing and dated inside the last-day window, so counted in the Service Fee.</summary>
        public bool Counted { get; set; }
        /// <summary>1.5% of Amount, rounded per transaction (only when Counted).</summary>
        public decimal Fee { get; set; }
        /// <summary>Set for a row that is dated inside the window by the 901 time but not in the Acutis report.</summary>
        public string Note { get; set; } = string.Empty;
        /// <summary>Every cell of the 901 report row joined with " | " (family, account holder, transaction id ...).</summary>
        public string Details { get; set; } = string.Empty;
    }

    // A Service Fee Report row (all its cells joined) and its Amount.
    public class ReportFeeLine
    {
        public string Details { get; set; } = string.Empty;
        public decimal Amount { get; set; }
    }

    // A school whose audit Service Fee differs from the Acutis Service Fee Report by more than rounding.
    public class ServiceFeeMismatch
    {
        public string SchoolCode { get; set; } = string.Empty;
        public string SchoolName { get; set; } = string.Empty;
        public decimal AuditAmount { get; set; }
        public decimal ReportAmount { get; set; }
        public List<ReportFeeLine> ReportRows { get; set; } = new();
    }

    // Shared between the verification step and the gap analysis step of the same scenario.
    public class ServiceFeeVerificationContext
    {
        public string WorkbookPath { get; set; } = string.Empty;
        public DateTime ReportStart { get; set; }
        public DateTime ReportEnd { get; set; }
        public List<ServiceFeeMismatch> Mismatches { get; set; } = new();
        /// <summary>Every school seen in the audit workbook or the report (audit/report amounts and report rows),
        /// so any school code listed in the feature can be analysed, not only the mismatched ones.</summary>
        public List<ServiceFeeMismatch> AllSchools { get; set; } = new();
    }

    // What the 901 report and the accounts created in the last 24 hrs show for one mismatched school.
    public class ServiceFeeGap
    {
        public ServiceFeeMismatch Mismatch { get; set; } = new();
        public List<Row901> Rows901 { get; set; } = new();
        public int CcCreated { get; set; }
        public int ECheckCreated { get; set; }
        public List<string> CreatedDetails { get; set; } = new();
        public string Error { get; set; } = string.Empty;
    }

    // Ledger Payments Model
    public class LedgerPayments
    {
        public string CCPayment { get; set; } = string.Empty;
        public string eCheckPayment { get; set; } = string.Empty;
        public string TotalPayment { get; set; } = string.Empty;
        public string TotalCharges { get; set; } = string.Empty;
    }
}