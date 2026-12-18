ALLAN AIRCRAFT — RePt REORDER POINT REPORT

WINDOWS SETUP
1. Extract all files from the ZIP into a writable folder.
2. Install Python 3.10 or newer for Windows, including the Python launcher
   and Tcl/Tk (Tkinter). The standard Python Windows installer includes these.
3. Double-click Install.cmd once. Internet access is needed for dependencies.
4. Double-click Run Report.cmd. Select an inventory directory and click
   Create Report. The window stays responsive while the report runs.
   Below the status, Started shows the operation's local timestamp and timezone;
   Elapsed shows hours:minutes:seconds. The timer resets for each run and stops
   on completion or failure, retaining the final duration until the next run.
5. Find the timestamped .xlsx and matching review log in the program folder,
   alongside Run Report.cmd. Always review the log for omissions
   and incomplete quantities. Existing reports and source cards are not changed.

CONFIGURATION
Edit config.json in a text editor. Example:
{
  "default_directory": "J:/",
  "sheet_name": ""
}
Forward slashes are easiest in JSON paths. A network path can be written as
"//server/share/Inventory". An empty default uses J:/.
The Browse button overrides this default for the current run.
An empty sheet_name reads the first worksheet in each workbook; set an exact
name if all cards use a different worksheet. One card is read per file.

OPTIONAL GMAIL DELIVERY
Open Gmail & recipients. Enter your sender address and use the Google button
to create an app password with 2-Step Verification enabled. Some managed
accounts restrict this option. Enter only the app password in the program.
Add each address and press Add. Uncheck to pause or Remove to delete.
Send Test Email uses the entered or saved credentials and sends only to the
sender without running a report or attaching files. Wait for the result,
then enable automatic email and Save to keep your changes.
The workbook title is RePt Report MM-DD-YYYY HH:MM (24-hour local time).
Windows filenames use HH-MM. Repeat runs in a minute add (2), (3), etc.
Each Create Report run sends the saved workbook to all checked addresses
in To, even for empty reports or reports with warnings. The log stays local.
Command-line runs never send. Check Gmail Sent before retrying after errors.
Settings are encrypted for your Windows account under
%LOCALAPPDATA%\Allan Aircraft\RePt\email.dat. Clear the sender and disable
delivery to forget the saved password. Revoke it at Google when no longer used.

REPORT RULES
A Part Number: complete filename without .xls/.xlsx (no guessed trimming).
B Stock: bottommost numeric cell in column I.
C Order: K5. D Dmnd: K4. E Last Tx: bottommost valid date in column A.
F Net Inv: Stock + Order - Dmnd. G RePt: K3.
H KC: "KC" if the filename starts with KC, ignoring case.
I hyperlink: link to the original file. J Pending Date. K Notes: blank.

Cards qualify when K3 is a real, finite numeric cell >= 0, including zero.
Booleans and numeric-looking text are not numeric cells. Negative K3 and
blank/text/error K3 cards are skipped and logged. Blank or invalid stock,
order, or demand is NOT assumed to be zero: qualifying cards remain in the
report with Net Inv blank and a log warning. Review these before ordering.

Yellow: Net Inv <= RePt. Blue: Order >= 900000 unless already yellow.
Remaining cards follow. Each group sorts alphabetically by Part Number,
ignoring case. Duplicate filenames in separate folders remain separate cards;
the source path breaks ties. Colors cover the full row, including blank Notes.

Pending Date is populated only when K5 >= 900000. The bottommost column B
cell containing the word PENDING (case-insensitive) determines the date in A.
If that row's date is invalid, J stays blank and the log warns; the program
does not fall back to an earlier PENDING row. Last Tx is the last valid date
by row position, not necessarily the greatest chronological date.
Excel dates, serial dates (1900/1904 calendars), ISO dates, and common US date
strings are supported. Ambiguous slash dates are interpreted month/day/year.

The report retains the legacy Arial 10 font and abbreviated data headings.
The old Done, P&D, x, and y spacer/workflow columns are omitted.
Re. Pt. becomes RePt; Data becomes Notes.
The first row is frozen and AutoFilter is enabled. Dates and quantities remain
typed values. The report is a snapshot: editing quantities does not recompute
Net Inv, colors, or group order. Rerun to refresh; notes in old reports remain
in those reports and are not carried forward automatically.

PRODUCTION COST HISTORY
L Comp Cost: numeric A2 or the trailing decimal cost in A2 text.
M Comp Cost Total: Comp Cost multiplied by current Stock.
N:P Run 1 Date, Quantity, Piece Cost (the bottommost TOTAL in column J).
Q:S Run 2; T:V Run 3; W:Y Run 4; Z:AB Run 5, all in the same order.
Quantity: nearest numeric value in D strictly above that TOTAL row.
Date: column A on that same quantity row, blank if missing/invalid.
Piece Cost: column L on the TOTAL row. No New Cost Total column is included.
Run columns use width 12.33 and two-line headers (Run number, then field).
The header row wraps text. Columns J:AB are centered. Thick black vertical
borders separate Comp Cost Total from Run 1 and each subsequent run group.

History is collected only for numeric K3 >= 0, including zero. With Include
all records selected, other cards can appear but their run history is blank.
Runs are the last five TOTAL matches by row position, newest first, not sorted
by calendar date. Matching ignores case and accepts TOTAL as a whole word.
The nearest numeric D quantity above each TOTAL determines the associated row;
later dates on rows without a numeric D quantity do not change the run date.
there is no fixed row-gap limit. Missing/invalid fields stay blank and are
logged. Incomplete TOTAL entries still occupy a run slot. Fewer than five
entries leave the unused slots blank. Source workbooks are never modified.
Both A2 and column L represent cost per piece. No typical-run selection,
outlier exclusion, or cost-discrepancy highlighting is applied yet.

IMPORTANT INPUT LIMITATION
Excel formula cells are read from their last saved calculated values. Python
does not calculate Excel formulas. Recalculate and save inventory workbooks
in Excel before running, especially if formulas or external links changed.
Missing cached quantities produce warnings (or a skip for K3); stale cached
values cannot be detected reliably. The program does not open Excel or macros.
Excel security settings may prompt before opening a file hyperlink.

ERROR HANDLING
Unreadable, corrupt, encrypted, or unsupported files are logged and scanning
continues. Unreadable subfolders are logged. Temporary ~$ lock files and
RePt Reports folders are excluded, as are files named RePt_Report_*.xlsx.
Directory symlinks are not followed. An empty result still creates a report
with headings and a diagnostic log. Check included/file counts in the popup.
Output permission or disk errors produce a visible error. Install the program
in a folder where you can write files. No source files are modified.

COMMAND LINE (OPTIONAL)
From the extracted folder:
.venv\Scripts\python.exe rept_report.py --directory "C:\Inventory"

VALIDATION
Automated fixture tests cover both .xls and .xlsx input, inclusion boundaries,
group/color precedence, alphabetical order, dates, pending selection, missing
quantities, bad files, recursion, links, frozen header, and AutoFilter.
Live Tkinter interaction and Excel rendering must be checked on your desktop.
Run the production-history regression checks with:
.venv\Scripts\python.exe -m unittest -v test_rept_report.py
