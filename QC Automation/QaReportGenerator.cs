using System;
using System.Collections.Generic;
using System.Drawing;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text.RegularExpressions;
using OfficeOpenXml;
using OfficeOpenXml.Style;

namespace QC_Automation
{
    public static class QaReportGenerator
    {
        // Palette: Navy / Slate executive theme
        private static readonly Color NavyBanner = Color.FromArgb(31, 78, 120);
        private static readonly Color SubBannerBg = Color.FromArgb(237, 242, 248);
        private static readonly Color TableHeaderBg = Color.FromArgb(47, 85, 151);
        private static readonly Color SectionHeaderBg = Color.FromArgb(217, 225, 242);
        private static readonly Color ZebraRowBg = Color.FromArgb(248, 250, 252);
        private static readonly Color BorderColor = Color.FromArgb(208, 215, 222);

        private static readonly Color HighBg = Color.FromArgb(250, 219, 216);
        private static readonly Color HighFg = Color.FromArgb(148, 49, 38);
        private static readonly Color MediumBg = Color.FromArgb(255, 242, 204);
        private static readonly Color MediumFg = Color.FromArgb(127, 96, 0);
        private static readonly Color LowBg = Color.FromArgb(226, 239, 218);
        private static readonly Color LowFg = Color.FromArgb(55, 86, 35);
        private static readonly Color InfoBg = Color.FromArgb(232, 244, 253);
        private static readonly Color InfoFg = Color.FromArgb(27, 79, 114);

        private class MasterChangeRowView
        {
            public string Priority { get; set; }
            public int PriorityRank { get; set; }
            public string ChangeType { get; set; }
            public int ChangeTypeRank { get; set; }
            public string EmployeeId { get; set; }
            public string EmployeeName { get; set; }
            public string ColumnName { get; set; }
            public string PreviousValue { get; set; }
            public string CurrentValue { get; set; }
            public string Delta { get; set; }
            public string InputCrossCheck { get; set; }
            public string WhatToCheck { get; set; }
        }

        public static void GenerateQaReport(string outputFile)
        {
            var differences = BuildAllDifferenceRecords();
            var masterChanges = BuildMasterChangeViews(differences);

            using (var package = new ExcelPackage())
            {
                var summarySheet = package.Workbook.Worksheets.Add("QA Summary");
                var diffSheet = package.Workbook.Worksheets.Add("QA Differences");
                var masterSheet = package.Workbook.Worksheets.Add("Master Changes (To Verify)");

                summarySheet.TabColor = NavyBanner;
                diffSheet.TabColor = differences.Count > 0 ? Color.FromArgb(192, 57, 43) : Color.FromArgb(39, 174, 96);
                masterSheet.TabColor = masterChanges.Count > 0 ? Color.FromArgb(211, 84, 0) : Color.FromArgb(39, 174, 96);

                int diffLastRow = PopulateDifferencesSheet(diffSheet, differences);
                int masterLastRow = PopulateMasterChangesSheet(masterSheet, masterChanges);
                PopulateSummarySheet(summarySheet, differences, masterChanges, diffLastRow, masterLastRow);

                package.SaveAs(new FileInfo(outputFile));
            }
        }

        //---------------------------------------------------------------------
        // DATA PREPARATION
        //---------------------------------------------------------------------

        private static List<QaDifferenceRecord> BuildAllDifferenceRecords()
        {
            var list = new List<QaDifferenceRecord>(Master.StructuredDifferences);

            // Fallback in case any legacy string was added directly to Master.Differences
            var capturedLegacy = new HashSet<string>(
                list.Where(x => !string.IsNullOrEmpty(x.LegacyText)).Select(x => x.LegacyText));

            foreach (string raw in Master.Differences)
            {
                if (capturedLegacy.Contains(raw))
                    continue;

                list.Add(ParseFallbackDifference(raw));
            }

            return list
                .OrderBy(d => GetPriorityRank(d.Severity))
                .ThenBy(d => d.CheckCategory)
                .ThenBy(d => d.Element)
                .ThenBy(d => d.EmployeeId, StringComparer.OrdinalIgnoreCase)
                .ToList();
        }

        private static QaDifferenceRecord ParseFallbackDifference(string item)
        {
            var parts = (item ?? "").Split('|');
            if (parts.Length < 4)
            {
                return new QaDifferenceRecord
                {
                    Severity = "High",
                    CheckCategory = "Other QA Check",
                    EmployeeId = parts.Length > 0 ? Program.NormalizeId(parts[0]) : "",
                    Element = parts.Length > 1 ? parts[1].Trim() : "(General)",
                    SourceSheet = "QA Check",
                    MasterOrGtnValue = parts.Length > 2 ? parts[2].Trim() : "",
                    InputValue = "",
                    Variance = "Needs Review",
                    WhatToCheck = "Review this QA flag (" + item + ") and verify against payroll input and master.",
                    LegacyText = item
                };
            }

            bool mandatoryMissing = parts.Any(p => Program.ShrinkString(p).Contains("mandatoryvaluemissing"));
            return new QaDifferenceRecord
            {
                Severity = "High",
                CheckCategory = mandatoryMissing ? "Mandatory Field Missing" : "Value Mismatch",
                EmployeeId = Program.NormalizeId(parts[0]),
                Element = parts[1].Trim(),
                SourceSheet = parts.Length > 4 ? parts[4].Replace("Sheet:", "").Trim() : "Payroll Input / GTN",
                MasterOrGtnValue = parts[2].Replace("Master:", "").Trim(),
                InputValue = parts[3].Replace("Input:", "").Trim(),
                Variance = "Mismatch",
                WhatToCheck = mandatoryMissing
                    ? "Mandatory value is missing in Input or Master. Check Query Sheet and update before payroll sign-off."
                    : "Compare Master/GTN value against Payroll Input and confirm which value is correct.",
                LegacyText = item
            };
        }

        private static List<MasterChangeRowView> BuildMasterChangeViews(List<QaDifferenceRecord> differences)
        {
            // Lookup of ComparisonAnnotations by (EmpId, ShrinkColumn)
            var annotationsByEmpAndCol = Master.ComparisonAnnotations
                .Where(a => !string.IsNullOrEmpty(a.EmpId) && !string.IsNullOrEmpty(a.MasterColumnName))
                .GroupBy(a => a.EmpId + "|" + Program.ShrinkString(a.MasterColumnName))
                .ToDictionary(g => g.Key, g => g.ToList(), StringComparer.OrdinalIgnoreCase);

            var diffsByEmp = differences
                .Where(d => !string.IsNullOrEmpty(d.EmployeeId))
                .GroupBy(d => d.EmployeeId, StringComparer.OrdinalIgnoreCase)
                .ToDictionary(g => g.Key, g => g.ToList(), StringComparer.OrdinalIgnoreCase);

            var views = new List<MasterChangeRowView>();

            foreach (var rec in Master.MasterHighlightRecords)
            {
                if (Master.IsAgeOrExperienceColumn(rec.ColumnName))
                    continue;

                string empId = Program.NormalizeId(rec.EmployeeId);
                string empName = !string.IsNullOrWhiteSpace(rec.EmployeeName)
                    ? rec.EmployeeName
                    : Master.ResolveEmployeeName(empId);

                diffsByEmp.TryGetValue(empId, out var empDiffs);

                if (rec.ChangeType == "Removed Employee")
                {
                    bool hasLeaverFlag = empDiffs != null && empDiffs.Any(d =>
                        d.SourceSheet.IndexOf("Leaver", StringComparison.OrdinalIgnoreCase) >= 0 ||
                        d.Element.IndexOf("Resigned", StringComparison.OrdinalIgnoreCase) >= 0 ||
                        d.Element.IndexOf("InActive", StringComparison.OrdinalIgnoreCase) >= 0);

                    views.Add(new MasterChangeRowView
                    {
                        Priority = "High",
                        PriorityRank = 1,
                        ChangeType = "Removed Employee",
                        ChangeTypeRank = 1,
                        EmployeeId = empId,
                        EmployeeName = empName,
                        ColumnName = rec.ColumnName,
                        PreviousValue = rec.PreviousValue,
                        CurrentValue = rec.CurrentValue,
                        Delta = "Exited / Removed",
                        InputCrossCheck = hasLeaverFlag
                            ? "Flagged in QA Differences (check Leavers Data)"
                            : "Not in Current Master — verify against Leavers Data",
                        WhatToCheck = "Employee was present in Previous Master but is missing from Current Master. Confirm whether this is an approved separation/FNF or an accidental omission in Current Master."
                    });
                }
                else if (rec.ChangeType == "New Joiner (Added)")
                {
                    int diffCount = empDiffs != null ? empDiffs.Count : 0;
                    string crossCheck = diffCount > 0
                        ? $"{diffCount} item(s) flagged in QA Differences"
                        : "Present in Current Master (check Joiner & CTC)";

                    views.Add(new MasterChangeRowView
                    {
                        Priority = diffCount > 0 ? "High" : "Medium",
                        PriorityRank = diffCount > 0 ? 1 : 2,
                        ChangeType = "New Joiner (Added)",
                        ChangeTypeRank = 3,
                        EmployeeId = empId,
                        EmployeeName = empName,
                        ColumnName = rec.ColumnName,
                        PreviousValue = rec.PreviousValue,
                        CurrentValue = rec.CurrentValue,
                        Delta = "New Hire",
                        InputCrossCheck = crossCheck,
                        WhatToCheck = diffCount > 0
                            ? "New joiner added in Current Master and has open items on 'QA Differences'. Verify onboarding fields in 'Joiner and Changes', bank details, and CTC setup."
                            : "New joiner added in Current Master (highlighted Green in New_Master). Confirm start date, statutory IDs, bank details, and salary structure against 'Joiner and Changes' and 'Payments and Deductions'."
                    });
                }
                else // Field Value Changed (Red cell in New_Master)
                {
                    string delta = ComputeDeltaText(rec.PreviousValue, rec.CurrentValue);
                    string colKey = empId + "|" + Program.ShrinkString(rec.ColumnName);

                    string crossCheck;
                    string priority;

                    if (annotationsByEmpAndCol.TryGetValue(colKey, out var anns) && anns.Count > 0)
                    {
                        var matched = anns.FirstOrDefault(a => a.IsMatch);
                        if (matched != null)
                        {
                            crossCheck = $"Matched in Input ({matched.SheetName})";
                            priority = "Low";
                        }
                        else
                        {
                            crossCheck = $"Mismatch in Input ({anns[0].SheetName}) — see QA Differences";
                            priority = "High";
                        }
                    }
                    else if (empDiffs != null && empDiffs.Any(d =>
                        Program.ShrinkString(d.Element) == Program.ShrinkString(rec.ColumnName) &&
                        d.CheckCategory == "Master Change Missing in Input"))
                    {
                        crossCheck = "Changed in Master; NOT in Input — see QA Differences";
                        priority = "High";
                    }
                    else if (empDiffs != null && empDiffs.Any(d =>
                        Program.ShrinkString(d.Element) == Program.ShrinkString(rec.ColumnName)))
                    {
                        crossCheck = "Flagged in QA Differences";
                        priority = "High";
                    }
                    else
                    {
                        crossCheck = "Not in Column Comparison config — verify manually";
                        priority = IsHighRiskMasterColumn(rec.ColumnName) ? "High" : "Medium";
                    }

                    string whatToCheck = BuildMasterChangeInstruction(rec.ColumnName, rec.PreviousValue, rec.CurrentValue, crossCheck);

                    views.Add(new MasterChangeRowView
                    {
                        Priority = priority,
                        PriorityRank = GetPriorityRank(priority),
                        ChangeType = "Field Value Changed",
                        ChangeTypeRank = 2,
                        EmployeeId = empId,
                        EmployeeName = empName,
                        ColumnName = rec.ColumnName,
                        PreviousValue = string.IsNullOrWhiteSpace(rec.PreviousValue) ? "(Blank)" : rec.PreviousValue,
                        CurrentValue = string.IsNullOrWhiteSpace(rec.CurrentValue) ? "(Blank)" : rec.CurrentValue,
                        Delta = delta,
                        InputCrossCheck = crossCheck,
                        WhatToCheck = whatToCheck
                    });
                }
            }

            return views
                .OrderBy(v => v.PriorityRank)
                .ThenBy(v => v.ChangeTypeRank)
                .ThenBy(v => v.EmployeeId, StringComparer.OrdinalIgnoreCase)
                .ThenBy(v => v.ColumnName, StringComparer.OrdinalIgnoreCase)
                .ToList();
        }

        private static string ComputeDeltaText(string prev, string curr)
        {
            if (string.IsNullOrWhiteSpace(prev) && !string.IsNullOrWhiteSpace(curr))
                return "Added (was blank)";
            if (!string.IsNullOrWhiteSpace(prev) && string.IsNullOrWhiteSpace(curr))
                return "Cleared (was populated)";

            if (double.TryParse(prev, NumberStyles.Any, CultureInfo.InvariantCulture, out double pNum) &&
                double.TryParse(curr, NumberStyles.Any, CultureInfo.InvariantCulture, out double cNum))
            {
                double diff = cNum - pNum;
                return diff.ToString("+#,##0.##;-#,##0.##;0", CultureInfo.InvariantCulture);
            }

            return "Value Updated";
        }

        private static bool IsHighRiskMasterColumn(string columnName)
        {
            string lower = (columnName ?? "").ToLowerInvariant();
            if (Regex.IsMatch(lower, @"^\d{3}\s"))
                return true;

            string[] highRiskKeywords =
            {
                "ctc", "salary", "basic", "hra", "allowance", "bonus", "deduction",
                "bank", "ifsc", "account", "micr", "pan", "uan", "pran",
                "pf", "pension", "esi", "pt", "lwf", "nps", "tax",
                "resign", "inactive", "left", "payrollcode", "status"
            };
            return highRiskKeywords.Any(k => lower.Contains(k));
        }

        private static string BuildMasterChangeInstruction(string columnName, string prevVal, string currVal, string crossCheck)
        {
            string prevDisplay = string.IsNullOrWhiteSpace(prevVal) ? "(Blank)" : prevVal;
            string currDisplay = string.IsNullOrWhiteSpace(currVal) ? "(Blank)" : currVal;
            string lower = (columnName ?? "").ToLowerInvariant();

            if (crossCheck.StartsWith("Matched in Input", StringComparison.OrdinalIgnoreCase))
            {
                return $"'{columnName}' changed from '{prevDisplay}' to '{currDisplay}' and matches Payroll Input. Confirm the change in Payroll Input has client/HR approval.";
            }
            if (crossCheck.Contains("QA Differences"))
            {
                return $"'{columnName}' changed from '{prevDisplay}' to '{currDisplay}' in Master, but does NOT match or is missing in Payroll Input. Check 'QA Differences' and confirm with client/HR why it changed.";
            }
            if (Regex.IsMatch(lower, @"^\d{3}\s") || lower.Contains("ctc") || lower.Contains("basic") ||
                lower.Contains("hra") || lower.Contains("allowance") || lower.Contains("salary") ||
                lower.Contains("bonus") || lower.Contains("gratuity") || lower.Contains("superann"))
            {
                return $"Verify why pay/CTC component '{columnName}' changed from '{prevDisplay}' to '{currDisplay}'. Check approved increment/revision sheet, 'Payments and Deductions', or CTC config.";
            }
            if (lower.Contains("resign") || lower.Contains("inactive") || lower.Contains("left") ||
                lower.Contains("payrollcode") || lower.Contains("status") || lower.Contains("retire"))
            {
                return $"Verify why exit/status field '{columnName}' changed from '{prevDisplay}' to '{currDisplay}'. Confirm against 'Leavers Data', FNF tracker, or HR separation approval.";
            }
            if (lower.Contains("bank") || lower.Contains("ifsc") || lower.Contains("account") || lower.Contains("micr") ||
                lower.Contains("pan") || lower.Contains("uan") || lower.Contains("pran") || lower.Contains("pension") ||
                lower.Contains("pf") || lower.Contains("esi") || lower.Contains("pt") || lower.Contains("lwf") ||
                lower.Contains("nps") || lower.Contains("aadhaar") || lower.Contains("passport") || lower.Contains("tax"))
            {
                return $"Verify why bank/statutory field '{columnName}' changed from '{prevDisplay}' to '{currDisplay}'. Check 'Beneficiaries Data' / 'Joiner and Changes' and supporting employee/HR documentation.";
            }
            if (lower.Contains("name") || lower.Contains("birth") || lower.Contains("gender") || lower.Contains("marital") ||
                lower.Contains("nationality") || lower.Contains("designation") || lower.Contains("grade") ||
                lower.Contains("location") || lower.Contains("cost") || lower.Contains("division") ||
                lower.Contains("email") || lower.Contains("mobile") || lower.Contains("report") ||
                lower.Contains("approver") || lower.Contains("confirm") || lower.Contains("probation") || lower.Contains("joined"))
            {
                return $"Confirm why profile/employment field '{columnName}' changed from '{prevDisplay}' to '{currDisplay}'. Check 'Joiner and Changes' or HR change approval.";
            }

            return $"Confirm why '{columnName}' changed from '{prevDisplay}' to '{currDisplay}' since last month and verify supporting HR/client documentation.";
        }

        private static int GetPriorityRank(string priority)
        {
            if (string.Equals(priority, "High", StringComparison.OrdinalIgnoreCase)) return 1;
            if (string.Equals(priority, "Medium", StringComparison.OrdinalIgnoreCase)) return 2;
            return 3;
        }

        //---------------------------------------------------------------------
        // SHEET 1: QA SUMMARY
        //---------------------------------------------------------------------

        private static void PopulateSummarySheet(
            ExcelWorksheet ws,
            List<QaDifferenceRecord> differences,
            List<MasterChangeRowView> masterChanges,
            int diffLastRow,
            int masterLastRow)
        {
            ws.View.ShowGridLines = true;

            // Title Banner
            ws.Cells[1, 1, 1, 6].Merge = true;
            ws.Cells[1, 1].Value = $"PAYROLL QA AUTOMATION REPORT — {Program.clientName?.ToUpperInvariant()}";
            StyleBanner(ws.Cells[1, 1, 1, 6], 15, true, NavyBanner, Color.White);
            ws.Row(1).Height = 30;

            ws.Cells[2, 1, 2, 6].Merge = true;
            ws.Cells[2, 1].Value = $"Payroll Period: {SafeGetPayrollMonth()}   |   Previous Master: {SafeGetPreviousMonth()}   |   Generated: {DateTime.Now:yyyy-MM-dd HH:mm}";
            StyleBanner(ws.Cells[2, 1, 2, 6], 10, false, SubBannerBg, NavyBanner);
            ws.Row(2).Height = 20;

            // Overall Status Banner
            int highQaCount = differences.Count(d => d.Severity == "High");
            int totalQaCount = differences.Count;
            int totalMasterChanges = masterChanges.Count;
            bool allClear = totalQaCount == 0 && totalMasterChanges == 0;

            ws.Cells[4, 1, 4, 6].Merge = true;
            ws.Cells[4, 1].Value = allClear
                ? "OVERALL STATUS: ALL CLEAR — No QA differences or unexpected Master changes detected."
                : $"OVERALL STATUS: ACTION REQUIRED — {totalQaCount} QA Difference(s) ({highQaCount} High Priority) and {totalMasterChanges} Master Change(s) to verify.";
            StyleBanner(ws.Cells[4, 1, 4, 6], 11, true, allClear ? LowBg : HighBg, allClear ? LowFg : HighFg);
            ws.Row(4).Height = 24;

            // Run Metadata Block
            int r = 6;
            ws.Cells[r, 1, r, 6].Merge = true;
            ws.Cells[r, 1].Value = "1. FILES & CONFIGURATION CHECKED";
            StyleSectionHeader(ws.Cells[r, 1, r, 6]);
            r++;

            WriteKeyValueRow(ws, r++, "Payroll Input File", SafeFileName(Program.payrollInputFile), "Current Month GTN", SafeFileName(Program.gtnFile));
            WriteKeyValueRow(ws, r++, "Current Master File", SafeFileName(Program.currentMasterFile), "Previous Master File", SafeFileName(Program.previousMasterFile));
            WriteKeyValueRow(ws, r++, "Column Comparison Config", SafeFileName(Program.columnComparisonConfigFile), "Client Rules Config", SafeFileName(Program.configFile));

            // Section 2: Executive QA Checklist Table
            r++;
            ws.Cells[r, 1, r, 6].Merge = true;
            ws.Cells[r, 1].Value = "2. QA CHECK SUMMARY — WHAT TO REVIEW";
            StyleSectionHeader(ws.Cells[r, 1, r, 6]);
            r++;

            string[] summaryHeaders = { "Report Sheet", "Check Category", "Priority", "Item Count", "Pending Sign-off", "What This Checks & Next Step" };
            WriteTableHeader(ws, r, summaryHeaders);
            r++;

            int mandatoryCount = differences.Count(d => d.CheckCategory == "Mandatory Field Missing");
            int inputMasterCount = differences.Count(d => d.CheckCategory == "Input vs Master Mismatch");
            int masterMissingInInputCount = differences.Count(d => d.CheckCategory == "Master Change Missing in Input");
            int varGtnCount = differences.Count(d => d.CheckCategory == "Variable Pay vs GTN");
            int ctcCount = differences.Count(d => d.CheckCategory == "CTC / Salary Check");
            int formulaErrCount = differences.Count(d => d.CheckCategory == "Formula / Config / Lookup Error" || d.CheckCategory == "Other QA Check" || d.CheckCategory == "Value Mismatch");

            int masterFieldChangedCount = masterChanges.Count(m => m.ChangeType == "Field Value Changed");
            int masterJoinerCount = masterChanges.Count(m => m.ChangeType == "New Joiner (Added)");
            int masterRemovedCount = masterChanges.Count(m => m.ChangeType == "Removed Employee");

            string diffSignOffFormula = diffLastRow >= 5
                ? $"=COUNTIFS('QA Differences'!B5:B{diffLastRow}, B{{ROW}}, 'QA Differences'!K5:K{diffLastRow}, \"Pending\")"
                : null;
            string masterSignOffFormula = masterLastRow >= 5
                ? $"=COUNTIFS('Master Changes (To Verify)'!B5:B{masterLastRow}, \"{{TYPE}}\", 'Master Changes (To Verify)'!K5:K{masterLastRow}, \"Pending\")"
                : null;

            r = WriteSummaryMetricRow(ws, r, "QA Differences", "Mandatory Field Missing", "High", mandatoryCount,
                diffSignOffFormula?.Replace("{ROW}", r.ToString()),
                "Mandatory fields blank in Input or Master. Check Query Sheet and obtain missing values from client/HR.");
            r = WriteSummaryMetricRow(ws, r, "QA Differences", "Input vs Master Mismatch", "High", inputMasterCount,
                diffSignOffFormula?.Replace("{ROW}", r.ToString()),
                "Payroll Input values differ from Current Master. Confirm authoritative source and align Master or Input.");
            r = WriteSummaryMetricRow(ws, r, "QA Differences", "Master Change Missing in Input", "Medium", masterMissingInInputCount,
                diffSignOffFormula?.Replace("{ROW}", r.ToString()),
                "Master field changed vs last month, but employee is absent from that Input sheet. Confirm HR approval.");
            r = WriteSummaryMetricRow(ws, r, "QA Differences", "Variable Pay vs GTN", "High", varGtnCount,
                diffSignOffFormula?.Replace("{ROW}", r.ToString()),
                "Differences between Variable Pay Inputs Data and GTN (amounts, missing employees, or unmapped elements).");
            r = WriteSummaryMetricRow(ws, r, "QA Differences", "CTC / Salary Check", "High", ctcCount,
                diffSignOffFormula?.Replace("{ROW}", r.ToString()),
                "New joiner / 1st-of-month revision pay components differ from Current Master CTC/salary columns.");
            r = WriteSummaryMetricRow(ws, r, "QA Differences", "Formula / Config / Lookup Error", "High", formulaErrCount,
                diffSignOffFormula?.Replace("{ROW}", r.ToString()),
                "Employee lookup or Config formula evaluation issue during validation. Review Config and Master IDs.");

            r = WriteSummaryMetricRow(ws, r, "Master Changes (To Verify)", "Field Value Changed (excl. Age & Exp)", "High / Medium", masterFieldChangedCount,
                masterSignOffFormula?.Replace("{TYPE}", "Field Value Changed"),
                "Cells highlighted Red in New_Master.xlsx (Age & Experience skipped). Confirm why each field changed vs last month.");
            r = WriteSummaryMetricRow(ws, r, "Master Changes (To Verify)", "New Joiner (Added)", "Medium", masterJoinerCount,
                masterSignOffFormula?.Replace("{TYPE}", "New Joiner (Added)"),
                "Employees highlighted Green in New_Master.xlsx. Confirm onboarding details, bank/statutory IDs, and CTC.");
            r = WriteSummaryMetricRow(ws, r, "Master Changes (To Verify)", "Removed Employee", "High", masterRemovedCount,
                masterSignOffFormula?.Replace("{TYPE}", "Removed Employee"),
                "Employees highlighted Coral in New_Master.xlsx (present last month, missing now). Confirm exit/FNF.");

            // Info row for skipped Age & Experience
            string skippedColsText = Master.SkippedAgeExperienceColumns.Count > 0
                ? string.Join(", ", Master.SkippedAgeExperienceColumns.OrderBy(x => x))
                : "Age, Experience columns";
            ws.Cells[r, 1].Value = "Auto-Skipped";
            ws.Cells[r, 2].Value = "Age & Experience Columns (Monthly Auto-Change)";
            ws.Cells[r, 3].Value = "Skipped";
            ws.Cells[r, 4].Value = Master.SkippedAgeExperienceCount;
            ws.Cells[r, 4].Style.Numberformat.Format = "#,##0";
            ws.Cells[r, 5].Value = "-";
            ws.Cells[r, 6].Value = $"Automatically excluded from 'Master Changes (To Verify)' because these change every month ({skippedColsText}).";
            StyleDataRow(ws, r, 6, InfoBg, InfoFg, wrapCol: 6);
            ws.Cells[r, 3].Style.HorizontalAlignment = ExcelHorizontalAlignment.Center;
            ws.Cells[r, 4].Style.HorizontalAlignment = ExcelHorizontalAlignment.Right;
            ws.Cells[r, 5].Style.HorizontalAlignment = ExcelHorizontalAlignment.Center;
            r++;

            // Section 3: Reviewer Step-by-Step Guide
            r++;
            ws.Cells[r, 1, r, 6].Merge = true;
            ws.Cells[r, 1].Value = "3. HOW TO PERFORM THE QA REVIEW (STEP-BY-STEP)";
            StyleSectionHeader(ws.Cells[r, 1, r, 6]);
            r++;

            string[] steps =
            {
                "Step 1 — Open 'QA Differences' and filter Priority = High: Resolve 'Mandatory Field Missing', 'Input vs Master Mismatch', 'Variable Pay vs GTN', and 'CTC / Salary Check' items first using the 'What to Check' column.",
                "Step 2 — Open 'Master Changes (To Verify)': Review all non-Age/Experience changes captured from New_Master.xlsx. Focus first on 'Removed Employee', 'Mismatch in Input', and 'Not auto-compared with Input' (salary, bank, exit, statutory fields).",
                "Step 3 — Cross-check Payroll Input Workbook (if needed): Open the copied Payroll_Data workbook in this run folder to inspect side-by-side '<Column> Master Value' and '<Column> True/False' columns.",
                "Step 4 — Record Sign-off: Use the 'Reviewer Sign-off' dropdown in column K on both detail sheets to mark each item as Resolved / Verified - Valid / Query Raised."
            };

            foreach (string step in steps)
            {
                ws.Cells[r, 1, r, 6].Merge = true;
                ws.Cells[r, 1].Value = step;
                ws.Cells[r, 1].Style.WrapText = true;
                ws.Cells[r, 1].Style.Font.Name = "Calibri";
                ws.Cells[r, 1].Style.Font.Size = 10;
                ws.Cells[r, 1].Style.VerticalAlignment = ExcelVerticalAlignment.Center;
                ws.Cells[r, 1, r, 6].Style.Fill.PatternType = ExcelFillStyle.Solid;
                ws.Cells[r, 1, r, 6].Style.Fill.BackgroundColor.SetColor(ZebraRowBg);
                ApplyThinBorders(ws.Cells[r, 1, r, 6]);
                ws.Row(r).Height = 28;
                r++;
            }

            // Section 4: Breakdown by Element / Column
            r++;
            ws.Cells[r, 1, r, 6].Merge = true;
            ws.Cells[r, 1].Value = "4. BREAKDOWN BY AFFECTED ELEMENT / MASTER COLUMN";
            StyleSectionHeader(ws.Cells[r, 1, r, 6]);
            r++;

            WriteTableHeader(ws, r, new[] { "Report Sheet", "Element / Master Column", "Category / Change Type", "Affected Rows", "High Priority Rows", "Primary Focus" });
            r++;

            var diffGroups = differences
                .GroupBy(d => new { d.Element, d.CheckCategory })
                .Select(g => new
                {
                    Sheet = "QA Differences",
                    Name = g.Key.Element,
                    Category = g.Key.CheckCategory,
                    Count = g.Count(),
                    HighCount = g.Count(x => x.Severity == "High"),
                    Hint = g.First().WhatToCheck
                });

            var masterGroups = masterChanges
                .GroupBy(m => new { m.ColumnName, m.ChangeType })
                .Select(g => new
                {
                    Sheet = "Master Changes (To Verify)",
                    Name = g.Key.ColumnName,
                    Category = g.Key.ChangeType,
                    Count = g.Count(),
                    HighCount = g.Count(x => x.Priority == "High"),
                    Hint = g.First().WhatToCheck
                });

            var combinedGroups = diffGroups.Concat(masterGroups)
                .OrderByDescending(g => g.HighCount)
                .ThenByDescending(g => g.Count)
                .ThenBy(g => g.Name)
                .ToList();

            if (combinedGroups.Count == 0)
            {
                ws.Cells[r, 1, r, 6].Merge = true;
                ws.Cells[r, 1].Value = "No affected elements or Master changes to summarize.";
                StyleDataRow(ws, r, 6, LowBg, LowFg, wrapCol: 1);
            }
            else
            {
                bool zebra = false;
                foreach (var grp in combinedGroups)
                {
                    ws.Cells[r, 1].Value = grp.Sheet;
                    ws.Cells[r, 2].Value = grp.Name;
                    ws.Cells[r, 3].Value = grp.Category;
                    ws.Cells[r, 4].Value = grp.Count;
                    ws.Cells[r, 4].Style.Numberformat.Format = "#,##0";
                    ws.Cells[r, 5].Value = grp.HighCount;
                    ws.Cells[r, 5].Style.Numberformat.Format = "#,##0";
                    ws.Cells[r, 6].Value = grp.Hint;

                    StyleDataRow(ws, r, 6, zebra ? ZebraRowBg : Color.White, Color.Black, wrapCol: 6);
                    ws.Cells[r, 4].Style.HorizontalAlignment = ExcelHorizontalAlignment.Right;
                    ws.Cells[r, 5].Style.HorizontalAlignment = ExcelHorizontalAlignment.Right;
                    if (grp.HighCount > 0)
                    {
                        ws.Cells[r, 5].Style.Fill.BackgroundColor.SetColor(HighBg);
                        ws.Cells[r, 5].Style.Font.Color.SetColor(HighFg);
                        ws.Cells[r, 5].Style.Font.Bold = true;
                    }
                    zebra = !zebra;
                    r++;
                }
            }

            ws.Column(1).Width = 26;
            ws.Column(2).Width = 34;
            ws.Column(3).Width = 24;
            ws.Column(4).Width = 14;
            ws.Column(5).Width = 16;
            ws.Column(6).Width = 65;
        }

        private static void WriteKeyValueRow(ExcelWorksheet ws, int row, string k1, string v1, string k2, string v2)
        {
            ws.Cells[row, 1].Value = k1;
            ws.Cells[row, 2, row, 3].Merge = true;
            ws.Cells[row, 2].Value = v1;
            ws.Cells[row, 4].Value = k2;
            ws.Cells[row, 5, row, 6].Merge = true;
            ws.Cells[row, 5].Value = v2;

            for (int c = 1; c <= 6; c++)
            {
                ws.Cells[row, c].Style.Font.Name = "Calibri";
                ws.Cells[row, c].Style.Font.Size = 10;
                ws.Cells[row, c].Style.VerticalAlignment = ExcelVerticalAlignment.Center;
            }
            ws.Cells[row, 1].Style.Font.Bold = true;
            ws.Cells[row, 4].Style.Font.Bold = true;
            ws.Cells[row, 1].Style.Fill.PatternType = ExcelFillStyle.Solid;
            ws.Cells[row, 1].Style.Fill.BackgroundColor.SetColor(SubBannerBg);
            ws.Cells[row, 4].Style.Fill.PatternType = ExcelFillStyle.Solid;
            ws.Cells[row, 4].Style.Fill.BackgroundColor.SetColor(SubBannerBg);
            ApplyThinBorders(ws.Cells[row, 1, row, 6]);
            ws.Row(row).Height = 20;
        }

        private static int WriteSummaryMetricRow(
            ExcelWorksheet ws,
            int row,
            string sheetName,
            string category,
            string priority,
            int count,
            string pendingFormula,
            string description)
        {
            ws.Cells[row, 1].Value = sheetName;
            ws.Cells[row, 2].Value = category;
            ws.Cells[row, 3].Value = priority;
            ws.Cells[row, 4].Value = count;
            ws.Cells[row, 4].Style.Numberformat.Format = "#,##0";

            if (!string.IsNullOrEmpty(pendingFormula) && count > 0)
            {
                ws.Cells[row, 5].Formula = pendingFormula.TrimStart('=');
                ws.Cells[row, 5].Style.Numberformat.Format = "#,##0";
            }
            else
            {
                ws.Cells[row, 5].Value = 0;
                ws.Cells[row, 5].Style.Numberformat.Format = "#,##0";
            }

            ws.Cells[row, 6].Value = description;

            StyleDataRow(ws, row, 6, count > 0 ? Color.White : ZebraRowBg, count > 0 ? Color.Black : Color.Gray, wrapCol: 6);
            ws.Cells[row, 3].Style.HorizontalAlignment = ExcelHorizontalAlignment.Center;
            ws.Cells[row, 4].Style.HorizontalAlignment = ExcelHorizontalAlignment.Right;
            ws.Cells[row, 5].Style.HorizontalAlignment = ExcelHorizontalAlignment.Right;

            if (count > 0)
            {
                ws.Cells[row, 4].Style.Font.Bold = true;
                ApplyPriorityStyle(ws.Cells[row, 3], priority.Contains("High") ? "High" : "Medium");
            }
            else
            {
                ApplyPriorityStyle(ws.Cells[row, 3], "Low");
            }

            return row + 1;
        }

        //---------------------------------------------------------------------
        // SHEET 2: QA DIFFERENCES
        //---------------------------------------------------------------------

        private static int PopulateDifferencesSheet(ExcelWorksheet ws, List<QaDifferenceRecord> differences)
        {
            ws.View.ShowGridLines = true;

            ws.Cells[1, 1, 1, 11].Merge = true;
            ws.Cells[1, 1].Value = $"QA DIFFERENCES — INPUT VS MASTER, VARIABLE VS GTN & CTC CHECKS ({Program.clientName})";
            StyleBanner(ws.Cells[1, 1, 1, 11], 14, true, NavyBanner, Color.White);
            ws.Row(1).Height = 28;

            ws.Cells[2, 1, 2, 11].Merge = true;
            ws.Cells[2, 1].Value = "Instructions: Filter by Priority or Check Category. Follow 'What to Check (Action Required)' for each row, then update 'Reviewer Sign-off'.";
            StyleBanner(ws.Cells[2, 1, 2, 11], 10, false, SubBannerBg, NavyBanner);
            ws.Row(2).Height = 20;

            int headerRow = 4;
            string[] headers =
            {
                "Priority",
                "Check Category",
                "Employee Number",
                "Employee Name",
                "Element / Column",
                "Source Sheet",
                "Master / GTN Value",
                "Input Value",
                "Variance / Status",
                "What to Check (Action Required)",
                "Reviewer Sign-off"
            };
            WriteTableHeader(ws, headerRow, headers);

            int row = headerRow + 1;
            if (differences.Count == 0)
            {
                ws.Cells[row, 1, row, 11].Merge = true;
                ws.Cells[row, 1].Value = "No QA differences detected across configured Column Comparison, Variable vs GTN, or CTC checks.";
                StyleDataRow(ws, row, 11, LowBg, LowFg, wrapCol: 1);
                ws.View.FreezePanes(headerRow + 1, 1);
                ws.Cells[headerRow, 1, row, 11].AutoFitColumns(10, 50);
                return row;
            }

            bool zebra = false;
            foreach (var item in differences)
            {
                string empName = Master.ResolveEmployeeName(item.EmployeeId);

                ws.Cells[row, 1].Value = item.Severity;
                ws.Cells[row, 2].Value = item.CheckCategory;
                ws.Cells[row, 3].Value = item.EmployeeId;
                ws.Cells[row, 4].Value = string.IsNullOrWhiteSpace(empName) ? "-" : empName;
                ws.Cells[row, 5].Value = item.Element;
                ws.Cells[row, 6].Value = item.SourceSheet;
                ws.Cells[row, 7].Value = item.MasterOrGtnValue;
                ws.Cells[row, 8].Value = item.InputValue;
                ws.Cells[row, 9].Value = item.Variance;
                ws.Cells[row, 10].Value = item.WhatToCheck;
                ws.Cells[row, 11].Value = "Pending";

                StyleDataRow(ws, row, 11, zebra ? ZebraRowBg : Color.White, Color.Black, wrapCol: 10);
                ApplyPriorityStyle(ws.Cells[row, 1], item.Severity);
                ws.Cells[row, 1].Style.HorizontalAlignment = ExcelHorizontalAlignment.Center;
                ws.Cells[row, 9].Style.HorizontalAlignment = ExcelHorizontalAlignment.Center;
                ws.Cells[row, 11].Style.HorizontalAlignment = ExcelHorizontalAlignment.Center;

                zebra = !zebra;
                row++;
            }

            int lastRow = row - 1;
            FinalizeDetailSheet(ws, headerRow, lastRow, 11,
                new[] { "Pending", "Resolved", "Query Raised", "Accepted" },
                new Dictionary<int, double>
                {
                    { 1, 11 },
                    { 2, 26 },
                    { 3, 16 },
                    { 4, 24 },
                    { 5, 24 },
                    { 6, 26 },
                    { 7, 22 },
                    { 8, 24 },
                    { 9, 20 },
                    { 10, 58 },
                    { 11, 18 }
                });

            return lastRow;
        }

        //---------------------------------------------------------------------
        // SHEET 3: MASTER CHANGES (TO VERIFY)
        //---------------------------------------------------------------------

        private static int PopulateMasterChangesSheet(ExcelWorksheet ws, List<MasterChangeRowView> masterChanges)
        {
            ws.View.ShowGridLines = true;

            ws.Cells[1, 1, 1, 11].Merge = true;
            ws.Cells[1, 1].Value = $"MASTER CHANGES (TO VERIFY) — MONTH-OVER-MONTH DIFFERENCES FROM NEW_MASTER ({Program.clientName})";
            StyleBanner(ws.Cells[1, 1, 1, 11], 14, true, NavyBanner, Color.White);
            ws.Row(1).Height = 28;

            ws.Cells[2, 1, 2, 11].Merge = true;
            ws.Cells[2, 1].Value = $"Captures Red/Green/Coral highlights from New_Master.xlsx (Age & Experience columns skipped: {Master.SkippedAgeExperienceCount} monthly auto-change(s) excluded). Verify why each item changed.";
            StyleBanner(ws.Cells[2, 1, 2, 11], 10, false, SubBannerBg, NavyBanner);
            ws.Row(2).Height = 20;

            int headerRow = 4;
            string[] headers =
            {
                "Priority",
                "Change Type",
                "Employee Number",
                "Employee Name",
                "Master Column / Area",
                "Previous Master Value",
                "Current Master Value",
                "Change / Delta",
                "Input Cross-Check",
                "What to Check (Action Required)",
                "Reviewer Sign-off"
            };
            WriteTableHeader(ws, headerRow, headers);

            int row = headerRow + 1;
            if (masterChanges.Count == 0)
            {
                ws.Cells[row, 1, row, 11].Merge = true;
                ws.Cells[row, 1].Value = "No Master changes detected between Previous Master and Current Master (after skipping Age & Experience columns).";
                StyleDataRow(ws, row, 11, LowBg, LowFg, wrapCol: 1);
                ws.View.FreezePanes(headerRow + 1, 1);
                ws.Cells[headerRow, 1, row, 11].AutoFitColumns(10, 50);
                return row;
            }

            bool zebra = false;
            foreach (var item in masterChanges)
            {
                ws.Cells[row, 1].Value = item.Priority;
                ws.Cells[row, 2].Value = item.ChangeType;
                ws.Cells[row, 3].Value = item.EmployeeId;
                ws.Cells[row, 4].Value = string.IsNullOrWhiteSpace(item.EmployeeName) ? "-" : item.EmployeeName;
                ws.Cells[row, 5].Value = item.ColumnName;
                ws.Cells[row, 6].Value = item.PreviousValue;
                ws.Cells[row, 7].Value = item.CurrentValue;
                ws.Cells[row, 8].Value = item.Delta;
                ws.Cells[row, 9].Value = item.InputCrossCheck;
                ws.Cells[row, 10].Value = item.WhatToCheck;
                ws.Cells[row, 11].Value = "Pending";

                StyleDataRow(ws, row, 11, zebra ? ZebraRowBg : Color.White, Color.Black, wrapCol: 10);
                ws.Cells[row, 9].Style.WrapText = true;
                ApplyPriorityStyle(ws.Cells[row, 1], item.Priority);
                ApplyChangeTypeStyle(ws.Cells[row, 2], item.ChangeType);

                ws.Cells[row, 1].Style.HorizontalAlignment = ExcelHorizontalAlignment.Center;
                ws.Cells[row, 2].Style.HorizontalAlignment = ExcelHorizontalAlignment.Center;
                ws.Cells[row, 8].Style.HorizontalAlignment = ExcelHorizontalAlignment.Center;
                ws.Cells[row, 11].Style.HorizontalAlignment = ExcelHorizontalAlignment.Center;

                zebra = !zebra;
                row++;
            }

            int lastRow = row - 1;
            FinalizeDetailSheet(ws, headerRow, lastRow, 11,
                new[] { "Pending", "Verified - Valid", "Query Raised", "Needs Correction" },
                new Dictionary<int, double>
                {
                    { 1, 11 },
                    { 2, 22 },
                    { 3, 16 },
                    { 4, 24 },
                    { 5, 25 },
                    { 6, 24 },
                    { 7, 24 },
                    { 8, 20 },
                    { 9, 34 },
                    { 10, 58 },
                    { 11, 18 }
                });

            return lastRow;
        }

        //---------------------------------------------------------------------
        // STYLING HELPERS
        //---------------------------------------------------------------------

        private static void StyleBanner(ExcelRange range, float fontSize, bool bold, Color bg, Color fg)
        {
            range.Style.Fill.PatternType = ExcelFillStyle.Solid;
            range.Style.Fill.BackgroundColor.SetColor(bg);
            range.Style.Font.Name = "Calibri";
            range.Style.Font.Size = fontSize;
            range.Style.Font.Bold = bold;
            range.Style.Font.Color.SetColor(fg);
            range.Style.VerticalAlignment = ExcelVerticalAlignment.Center;
            range.Style.HorizontalAlignment = ExcelHorizontalAlignment.Left;
            range.Style.Indent = 1;
        }

        private static void StyleSectionHeader(ExcelRange range)
        {
            range.Style.Fill.PatternType = ExcelFillStyle.Solid;
            range.Style.Fill.BackgroundColor.SetColor(SectionHeaderBg);
            range.Style.Font.Name = "Calibri";
            range.Style.Font.Size = 11;
            range.Style.Font.Bold = true;
            range.Style.Font.Color.SetColor(NavyBanner);
            range.Style.VerticalAlignment = ExcelVerticalAlignment.Center;
            ApplyThinBorders(range);
        }

        private static void WriteTableHeader(ExcelWorksheet ws, int row, string[] headers)
        {
            for (int i = 0; i < headers.Length; i++)
            {
                var cell = ws.Cells[row, i + 1];
                cell.Value = headers[i];
                cell.Style.Fill.PatternType = ExcelFillStyle.Solid;
                cell.Style.Fill.BackgroundColor.SetColor(TableHeaderBg);
                cell.Style.Font.Name = "Calibri";
                cell.Style.Font.Size = 10.5f;
                cell.Style.Font.Bold = true;
                cell.Style.Font.Color.SetColor(Color.White);
                cell.Style.VerticalAlignment = ExcelVerticalAlignment.Center;
                cell.Style.HorizontalAlignment = ExcelHorizontalAlignment.Left;
                cell.Style.WrapText = true;
            }
            ApplyThinBorders(ws.Cells[row, 1, row, headers.Length]);
            ws.Row(row).Height = 24;
        }

        private static void StyleDataRow(ExcelWorksheet ws, int row, int colCount, Color bg, Color fg, int wrapCol)
        {
            var rowRange = ws.Cells[row, 1, row, colCount];
            rowRange.Style.Fill.PatternType = ExcelFillStyle.Solid;
            rowRange.Style.Fill.BackgroundColor.SetColor(bg);
            rowRange.Style.Font.Name = "Calibri";
            rowRange.Style.Font.Size = 10;
            rowRange.Style.Font.Color.SetColor(fg);
            rowRange.Style.VerticalAlignment = ExcelVerticalAlignment.Top;

            if (wrapCol >= 1 && wrapCol <= colCount)
                ws.Cells[row, wrapCol].Style.WrapText = true;

            ApplyThinBorders(rowRange);
        }

        private static void ApplyPriorityStyle(ExcelRange cell, string priority)
        {
            cell.Style.Font.Bold = true;
            cell.Style.Fill.PatternType = ExcelFillStyle.Solid;
            if (string.Equals(priority, "High", StringComparison.OrdinalIgnoreCase))
            {
                cell.Style.Fill.BackgroundColor.SetColor(HighBg);
                cell.Style.Font.Color.SetColor(HighFg);
            }
            else if (string.Equals(priority, "Medium", StringComparison.OrdinalIgnoreCase))
            {
                cell.Style.Fill.BackgroundColor.SetColor(MediumBg);
                cell.Style.Font.Color.SetColor(MediumFg);
            }
            else
            {
                cell.Style.Fill.BackgroundColor.SetColor(LowBg);
                cell.Style.Font.Color.SetColor(LowFg);
            }
        }

        private static void ApplyChangeTypeStyle(ExcelRange cell, string changeType)
        {
            cell.Style.Font.Bold = true;
            cell.Style.Fill.PatternType = ExcelFillStyle.Solid;
            if (changeType == "Removed Employee")
            {
                cell.Style.Fill.BackgroundColor.SetColor(HighBg);
                cell.Style.Font.Color.SetColor(HighFg);
            }
            else if (changeType == "New Joiner (Added)")
            {
                cell.Style.Fill.BackgroundColor.SetColor(LowBg);
                cell.Style.Font.Color.SetColor(LowFg);
            }
            else
            {
                cell.Style.Fill.BackgroundColor.SetColor(MediumBg);
                cell.Style.Font.Color.SetColor(MediumFg);
            }
        }

        private static void ApplyThinBorders(ExcelRange range)
        {
            range.Style.Border.Top.Style = ExcelBorderStyle.Thin;
            range.Style.Border.Bottom.Style = ExcelBorderStyle.Thin;
            range.Style.Border.Left.Style = ExcelBorderStyle.Thin;
            range.Style.Border.Right.Style = ExcelBorderStyle.Thin;
            range.Style.Border.Top.Color.SetColor(BorderColor);
            range.Style.Border.Bottom.Color.SetColor(BorderColor);
            range.Style.Border.Left.Color.SetColor(BorderColor);
            range.Style.Border.Right.Color.SetColor(BorderColor);
        }

        private static void FinalizeDetailSheet(
            ExcelWorksheet ws,
            int headerRow,
            int lastRow,
            int totalCols,
            string[] signOffOptions,
            Dictionary<int, double> explicitWidths)
        {
            ws.View.FreezePanes(headerRow + 1, 1);
            ws.Cells[headerRow, 1, lastRow, totalCols].AutoFilter = true;

            if (lastRow > headerRow)
            {
                string signOffAddress = ExcelCellBase.GetAddress(headerRow + 1, totalCols, lastRow, totalCols);
                var validation = ws.DataValidations.AddListValidation(signOffAddress);
                validation.ShowErrorMessage = true;
                validation.ErrorTitle = "Invalid Sign-off Status";
                validation.Error = "Select a status from the dropdown list.";
                foreach (string opt in signOffOptions)
                    validation.Formula.Values.Add(opt);
            }

            ws.Cells[headerRow, 1, lastRow, totalCols].AutoFitColumns(10, 48);
            foreach (var kv in explicitWidths)
                ws.Column(kv.Key).Width = kv.Value;
        }

        private static string SafeFileName(string path)
        {
            return string.IsNullOrWhiteSpace(path) ? "(Not Loaded)" : Path.GetFileName(path);
        }

        private static string SafeGetPayrollMonth()
        {
            try { return string.IsNullOrWhiteSpace(Program.payrollInputFile) ? "-" : Program.GetPayrollMonthLabel(); }
            catch { return "-"; }
        }

        private static string SafeGetPreviousMonth()
        {
            try { return string.IsNullOrWhiteSpace(Program.payrollInputFile) ? "-" : Program.GetPreviousPayrollMonthLabel(); }
            catch { return "-"; }
        }
    }
}
