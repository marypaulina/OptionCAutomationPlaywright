using Microsoft.Playwright;
using OptionCSMSAutomationPlayWright.Model;
using OptionCSMSAutomationPlayWright.SISPages;
using TechTalk.SpecFlow;
using static OptionCSMSAutomationPlayWright.SISPages.BasePageObject;
using Table = TechTalk.SpecFlow.Table;

namespace OptionCSMSAutomationPlayWright.StepDefinitions
{
    [Binding]
    public sealed class MMAuditStepDefinitions
    {
        private readonly IPage page; // Using Playwright's IPage instead of IWebDriver
        private readonly MMAuditPages mmPage;
        private readonly ServiceFeeVerificationContext verificationContext;
        //private readonly WaitHelper objWaitHelper;
        public MMAuditStepDefinitions(IPage page, WaitHelper objWaitHelper, ServiceFeeVerificationContext verificationContext) // Constructor
        {
            this.page = page;
            this.verificationContext = verificationContext;
            //this.objWaitHelper = objWaitHelper;
            this.mmPage = new MMAuditPages(page, objWaitHelper);

        }

        [Given(@"Acutis User has successfully launched")]
        public async Task GivenAcutisUserHasSuccessfullyLaunched(Table userCredentialsTable)
        {

            if (userCredentialsTable != null && userCredentialsTable.Rows.Count > 0)
            {
                await mmPage.LoadURLAsync(userCredentialsTable.Rows[0]["URL"]); //This is to load the URL
                await mmPage.EnterAcutisCredentialsAsync(userCredentialsTable.Rows[0]["Username"], userCredentialsTable.Rows[0]["Password"]); //This is to enter the acutis user credentials
            }
        }

        [Given(@"Open all the MM schools and audit the fee details everyday")]
        public async Task GivenOpenAllTheMMSchoolsAndAuditTheFeeDetailsEveryday(Table auditTable)
        {
            var failures = new List<Exception>();
            int total = auditTable.Rows.Count;
            var failedRows = new List<int>();
            bool aborted = false;

            // The school list is variable (any count, any order). Excel rows are keyed by school code.
            // Schools already audited successfully today (same dated workbook) are skipped; schools that are
            // new or marked FAILED are run. If everything listed already succeeded, all of them are refreshed.
            var schoolCodes = auditTable.Rows.Select(r => r["SchoolCode"]).ToList();
            var runIndexes = mmPage.PrepareAuditOutputs(schoolCodes);
            if (runIndexes.Count != total)
            {
                await mmPage.LogAuditIssueAsync(
                    $"RESUME - running {runIndexes.Count} of {total} listed school(s) (new or previously failed): " +
                    string.Join(", ", runIndexes.Select(r => schoolCodes[r])));
            }

            // Pass 1: the schools that need to run
            for (int n = 0; n < runIndexes.Count; n++)
            {
                int i = runIndexes[n];
                if (!await AuditSchoolAsync(auditTable, i, total, null))
                {
                    failedRows.Add(i);
                }

                if (n != runIndexes.Count - 1 && !await TryBackToAcutisAsync(auditTable.Rows[i]["SchoolCode"], failures))
                {
                    aborted = true;
                    break;
                }
            }

            // Pass 2: only the schools that failed in pass 1
            if (failedRows.Count > 0 && !aborted)
            {
                await mmPage.LogAuditIssueAsync(
                    $"RETRY PASS - re-running {failedRows.Count} failed school(s): " +
                    string.Join(", ", failedRows.Select(r => auditTable.Rows[r]["SchoolCode"])));

                if (await TryBackToAcutisAsync("retry start", failures))
                {
                    for (int k = 0; k < failedRows.Count; k++)
                    {
                        int i = failedRows[k];
                        var retryFailures = new List<Exception>();
                        if (!await AuditSchoolAsync(auditTable, i, total, retryFailures))
                        {
                            failures.AddRange(retryFailures); // still failing after retry
                        }

                        if (k != failedRows.Count - 1 &&
                            !await TryBackToAcutisAsync(auditTable.Rows[i]["SchoolCode"], failures))
                        {
                            break;
                        }
                    }
                }
            }
            else if (failedRows.Count > 0)
            {
                failures.Add(new InvalidOperationException(
                    "Retry pass skipped because the browser could not return to Acutis."));
            }

            if (failures.Count > 0)
            {
                throw new AggregateException(
                    $"The school audit completed with {failures.Count} error(s) after the retry pass. Text log: {mmPage.path}",
                    failures);
            }
        }

        // Service Fee verification: for each school whose audit Service Fee differs from the Acutis Service Fee Report
        // by more than rounding, run its 901 report and the accounts created in the last 24 hrs and write the
        // gap analysis into the "Service Fee Gap Analysis" sheet of the audit workbook.
        // The schools analysed are every mismatched school plus any SchoolCode listed in the step's table (the table
        // may be empty or omitted to analyse only the mismatches). Any school code can be added.
        [Then(@"Analyse the Service Fee gap of every mismatched school and of the schools listed below by running the 901 report and the accounts created in the last 24 hours and add it to the verification sheet")]
        public async Task ThenAnalyseTheServiceFeeGap(Table schoolTable)
        {
            if (string.IsNullOrEmpty(verificationContext.WorkbookPath))
                throw new InvalidOperationException("The Service Fee verification step has not run, so there is no audit workbook to update.");

            var targets = new List<ServiceFeeMismatch>(verificationContext.Mismatches);
            foreach (var row in schoolTable?.Rows ?? Enumerable.Empty<TableRow>())
            {
                string code = row["SchoolCode"].Trim();
                if (code.Length == 0 || targets.Any(t => string.Equals(t.SchoolCode, code, StringComparison.OrdinalIgnoreCase)))
                    continue;
                var known = verificationContext.AllSchools.FirstOrDefault(s => string.Equals(s.SchoolCode, code, StringComparison.OrdinalIgnoreCase));
                targets.Add(known ?? new ServiceFeeMismatch { SchoolCode = code, SchoolName = $"School {code} (not in the audit sheet or the report)" });
            }

            var gaps = new List<ServiceFeeGap>();
            foreach (var mismatch in targets)
            {
                Console.WriteLine($"Gap analysis for {mismatch.SchoolName} ({mismatch.SchoolCode}): audit {mismatch.AuditAmount:0.00} vs report {mismatch.ReportAmount:0.00}.");
                gaps.Add(await mmPage.AnalyseServiceFeeGapAsync(mismatch));
            }

            mmPage.WriteServiceFeeGapSheet(
                verificationContext.WorkbookPath, gaps, verificationContext.ReportStart, verificationContext.ReportEnd);
        }

        // TEMPORARY: re-count only "Acts Activated (Last 24 hrs)" for each listed school and update just that column.
        /* Temporary logic - commented out; uncomment to re-run.
        [Given(@"Refresh only the Acts Activated count for the listed schools")]
        public async Task GivenRefreshOnlyTheActsActivatedCountForTheListedSchools(Table auditTable)
        {
            var failed = new List<string>();
            for (int i = 0; i < auditTable.Rows.Count; i++)
            {
                string code = auditTable.Rows[i]["SchoolCode"];
                try
                {
                    await mmPage.OpenSchoolAsync(code);
                    await mmPage.HandleMMMaintenancePopupIfPresentAsync();
                    await mmPage.HandleMMReactivatedPopupIfPresentAsync();
                    await mmPage.NavigateToFeeManagementAsync();
                    await mmPage.RefreshActivatedLast24HoursAsync(code);
                }
                catch (Exception ex)
                {
                    failed.Add(code);
                    Console.Error.WriteLine($"Acts Activated refresh failed for {code}: {ex.Message}");
                }

                if (i != auditTable.Rows.Count - 1)
                {
                    try { await mmPage.BackToAcutisAsync(); }
                    catch (Exception ex)
                    {
                        Console.Error.WriteLine($"Could not return to Acutis after {code}: {ex.Message}");
                        failed.AddRange(Enumerable.Range(i + 1, auditTable.Rows.Count - i - 1)
                            .Select(k => auditTable.Rows[k]["SchoolCode"]));
                        break;
                    }
                }
            }

            if (failed.Count > 0)
                throw new InvalidOperationException("Acts Activated refresh failed for: " + string.Join(", ", failed));
        }
        */

        // Audits one school and writes its Excel row / text log. Returns false when it failed.
        private async Task<bool> AuditSchoolAsync(Table auditTable, int i, int total, List<Exception>? failureSink)
        {
            Report objreport = new Report();
            LedgerPayments ledgerPayments = new LedgerPayments();
            DashboardAmount dashboardAmount = new DashboardAmount();

            string schoolIdentifier = auditTable.Rows[i]["SchoolCode"];
            string startDate = auditTable.Rows[i]["StartDate"];
            try
            {
                await mmPage.OpenSchoolAsync(schoolIdentifier); // Search and open the school
                await mmPage.HandleMMMaintenancePopupIfPresentAsync();
                await mmPage.HandleMMReactivatedPopupIfPresentAsync();
                await mmPage.NavigateToFeeManagementAsync(); // Navigate to Fee Management
                Console.WriteLine("Landed in Fee Management page");
                ledgerPayments = await mmPage.GetChargesPaymentsAsync();// Verify charges, payments posted in last 24 hrs from the ledger
                if (schoolIdentifier != "4291" && schoolIdentifier != "5940" && schoolIdentifier != "8518")
                {
                    dashboardAmount = await mmPage.VerifySchoolMMDashboardAsync(startDate);// Open dashboard, filter current school year, and read data
                }
                await mmPage.VerifyFeeManagementAsync(); // Open the Fee Management page
                objreport = await mmPage.LoopFilterAsync(schoolIdentifier);// Loop through all MM reports and get values
                await mmPage.VerifyAccountStatusAsync(objreport);// Track account status
                await mmPage.WriteAuditReportInExcel(objreport, ledgerPayments, dashboardAmount, schoolIdentifier, startDate);// Write values to Excel
                return true;
            }
            catch (Exception exception)
            {
                var schoolFailure = new InvalidOperationException(
                    $"Audit failed for school '{schoolIdentifier}' (start date {startDate}).",
                    exception);
                Console.Error.WriteLine(schoolFailure);
                var sink = failureSink ?? new List<Exception>();
                sink.Add(schoolFailure);

                try
                {
                    await mmPage.RecordSchoolAuditFailureAsync(schoolIdentifier, startDate, exception);
                }
                catch (Exception recordException)
                {
                    sink.Add(new InvalidOperationException(
                        $"Could not record the failure for school '{schoolIdentifier}' in the audit outputs.",
                        recordException));
                }
                return false;
            }
        }

        private async Task<bool> TryBackToAcutisAsync(string context, List<Exception> failures)
        {
            try
            {
                await mmPage.BackToAcutisAsync();
                return true;
            }
            catch (Exception recoveryException)
            {
                string recoveryMessage = $"Could not return to Acutis after '{context}'; remaining schools were not run.";
                failures.Add(new InvalidOperationException(recoveryMessage, recoveryException));
                Console.Error.WriteLine(recoveryMessage);
                try
                {
                    await mmPage.LogAuditIssueAsync($"{recoveryMessage} {recoveryException.Message}");
                }
                catch (Exception logException)
                {
                    failures.Add(new InvalidOperationException("Could not log the audit issue after recovery failed.", logException));
                }
                return false;
            }
        }
    }
}
