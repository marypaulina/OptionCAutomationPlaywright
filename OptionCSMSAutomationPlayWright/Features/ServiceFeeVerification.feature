Feature: ServiceFeeVerification

Cross-verifies the "Service Fee Amount" (column K) of every school in today's audit workbook with the Acutis
Service Fee Report and writes the result to a new "Service Fee Verification" sheet of the same workbook.
Matches are green, rounding differences (a few cents) yellow, mismatches red, and schools missing on one side orange.
Schools listed in the last step (plus every mismatched school) get a gap analysis section in the same sheet.
Run it after the MM audit has filled column K (the workbook D:\File\<MMddyyyy>- AuditSummary.xlsx must be closed in Excel).

@Sprint_01 @Functional
Scenario: 001_Cross verify the Service Fee Amount of each school in the audit workbook with the Acutis Service Fee Report
	Given Acutis User has successfully launched
	| URL                         | Username             | Password  |
	| https://acutis.optionc.com/ | jclement@optionc.com | viper@123 |
	# eCheck Service Fee Report (yesterday; Friday to Sunday of the previous week when run on a Monday)
	When Go to the Reports menu, eCheck Report and open the Service Fee Report tab
	And Select the Processing Start Date and Processing End Date as yesterday (Friday to Sunday of the previous week on a Monday) and click Run Report
	Then Compare the Service Fee Amount of each school in the audit workbook with the Service Fee Report and highlight the differences in a new sheet
	# Gap analysis: every mismatched school is analysed automatically; add any other school code below to analyse it too
	# (the header row alone = mismatched schools only). Result is a section below the table in the "Service Fee Verification" sheet.
	And Analyse the Service Fee gap of every mismatched school and of the schools listed below by running the 901 report and the accounts created in the last 24 hours and add it to the verification sheet
	| SchoolCode |
	| 8188       |
