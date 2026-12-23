using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text.RegularExpressions;
using Antlr.Runtime;
using OfficeOpenXml;

namespace QC_Automation
{
    public class QaDifferenceRecord
    {
        public string Severity { get; set; }
        public string CheckCategory { get; set; }
        public string EmployeeId { get; set; }
        public string Element { get; set; }
        public string SourceSheet { get; set; }
        public string MasterOrGtnValue { get; set; }
        public string InputValue { get; set; }
        public string Variance { get; set; }
        public string WhatToCheck { get; set; }
        public string LegacyText { get; set; }
    }

    public class MasterHighlightRecord
    {
        public string ChangeType { get; set; }
        public string EmployeeId { get; set; }
        public string EmployeeName { get; set; }
        public string ColumnName { get; set; }
        public string PreviousValue { get; set; }
        public string CurrentValue { get; set; }
    }

    public class Master
    {
        public static string basePath = AppDomain.CurrentDomain.BaseDirectory;
        public static string sourceFolder = Path.Combine(basePath, "Input");
        public static string OutputClientFolder = Path.Combine(basePath, "Input");

        public static List<string> Differences = new List<string>();
        public static List<QaDifferenceRecord> StructuredDifferences = new List<QaDifferenceRecord>();
        public static List<MasterHighlightRecord> MasterHighlightRecords = new List<MasterHighlightRecord>();
        public static int SkippedAgeExperienceCount = 0;
        public static HashSet<string> SkippedAgeExperienceColumns = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

        public class ComparisonAnnotation
        {
            public string EmpId { get; set; }
            public string SheetName { get; set; }
            public string InputColumnName { get; set; }
            public string MasterColumnName { get; set; }
            public int HeaderRow { get; set; } = 1;
            public int InputColumn { get; set; }
            public int InputRow { get; set; }
            public string MasterValue { get; set; }
            public bool IsMatch { get; set; }
        }

        public static List<ComparisonAnnotation> ComparisonAnnotations = new List<ComparisonAnnotation>();

        // Header of column A in the current master (the employee id column).
        public static string MasterIdHeader = "";
        private static readonly string[] EmployeeIdHeaders =
        {
            "hrid", "employeenumber", "employeeid", "empid", "employeeno", "empno",
            "employeecode", "empcode", "hrno", "personnelnumber"
        };
        private static readonly HashSet<string> loggedIdColumns = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

        /// <summary>
        /// Locates a column header on an input worksheet. Checks row 1 first,
        /// then scans rows below row 1 if not found in row 1.
        /// </summary>
        public static (int headerRow, int columnIndex, int matchCount) FindInputColumnHeader(ExcelWorksheet sheet, string columnName)
        {
            if (sheet == null || sheet.Dimension == null)
                return (-1, -1, 0);

            string wantedHeader = Program.ShrinkString(columnName);
            if (string.IsNullOrEmpty(wantedHeader))
                return (-1, -1, 0);

            int endRow = sheet.Dimension.End.Row;
            int endCol = sheet.Dimension.End.Column;

            for (int r = 1; r <= endRow; r++)
            {
                int firstCol = -1;
                int count = 0;
                for (int c = 1; c <= endCol; c++)
                {
                    if (Program.ShrinkString(sheet.Cells[r, c].Text) == wantedHeader)
                    {
                        if (firstCol < 0)
                            firstCol = c;
                        count++;
                    }
                }

                if (count > 0)
                    return (r, count == 1 ? firstCol : -1, count);
            }

            return (-1, -1, 0);
        }

        // Finds the employee-id column by header name on the given header row (master's id header
        // first, then common names). Falls back to column B, which the old code assumed for every sheet.
        public static int FindEmployeeIdColumn(ExcelWorksheet sheet, int headerRow = 1)
        {
            int lastCol = sheet.Dimension.End.Column;
            var wanted = new List<string>();
            if (!string.IsNullOrWhiteSpace(MasterIdHeader))
                wanted.Add(Program.ShrinkString(MasterIdHeader));
            wanted.AddRange(EmployeeIdHeaders);

            int found = -1;
            foreach (string name in wanted)
            {
                for (int c = 1; c <= lastCol; c++)
                {
                    if (Program.ShrinkString(sheet.Cells[headerRow, c].Text) == name)
                    {
                        found = c;
                        break;
                    }
                }
                if (found > 0)
                    break;
            }

            bool usedFallback = found < 1;
            if (usedFallback)
                found = 2;

            if (loggedIdColumns.Add(sheet.Name + "|" + headerRow))
                Program.Log("Sheet '" + sheet.Name + "': employee id read from column " + found +
                            " ('" + sheet.Cells[headerRow, found].Text + "')" +
                            (headerRow > 1 ? " at row " + headerRow : "") +
                            (usedFallback ? " - no known id header found, defaulted to column B." : "."));
            return found;
        }

        public static Dictionary<string, Dictionary<string, string>> MasterData
            = new Dictionary<string, Dictionary<string, string>>();
        public static HashSet<string> newjoiners = new HashSet<string>();
        public static Dictionary<string, Dictionary<string, string>> CurrentGTNData
            = new Dictionary<string, Dictionary<string, string>>();
        // Column → (EmpId → NewValue)
        public static Dictionary<string, Dictionary<string, string>> MasterChanges
            = new Dictionary<string, Dictionary<string, string>>();

        /// <summary>
        /// Returns true for monthly auto-incrementing Age and Experience columns
        /// (without false-matching unrelated columns like Manager Tier Desc, NPS Percentage %,
        /// Override_PensionAge, or Expat PF).
        /// </summary>
        public static bool IsAgeOrExperienceColumn(string columnName)
        {
            if (string.IsNullOrWhiteSpace(columnName))
                return false;

            string trimmed = columnName.Trim();
            if (Regex.IsMatch(trimmed, @"^(emp(loyee)?[\s_]*)?age([\s_]*(\(.*\)|in[\s_]*years?))?$", RegexOptions.IgnoreCase))
                return true;

            if (Regex.IsMatch(trimmed, @"experience|\bexp\b", RegexOptions.IgnoreCase))
                return true;

            return false;
        }

        /// <summary>
        /// Records a QA difference in both the legacy string list and the structured report list.
        /// </summary>
        public static void AddDifference(
            string legacyText,
            string severity,
            string checkCategory,
            string employeeId,
            string element,
            string sourceSheet,
            string masterOrGtnValue,
            string inputValue,
            string variance,
            string whatToCheck)
        {
            Differences.Add(legacyText);
            StructuredDifferences.Add(new QaDifferenceRecord
            {
                Severity = severity,
                CheckCategory = checkCategory,
                EmployeeId = Program.NormalizeId(employeeId),
                Element = element?.Trim() ?? "",
                SourceSheet = sourceSheet?.Trim() ?? "",
                MasterOrGtnValue = masterOrGtnValue ?? "",
                InputValue = inputValue ?? "",
                Variance = variance ?? "",
                WhatToCheck = whatToCheck ?? "",
                LegacyText = legacyText
            });
        }

        /// <summary>
        /// Resolves the employee's display name from loaded Master or GTN dictionaries.
        /// </summary>
        public static string ResolveEmployeeName(string empId)
        {
            string normalizedId = Program.NormalizeId(empId);
            if (string.IsNullOrEmpty(normalizedId))
                return "";

            string name = TryGetNameFromDict(MasterData, normalizedId)
                ?? TryGetNameFromDict(Program.CurrentEmployeeMaster, empId)
                ?? TryGetNameFromDict(Program.CurrentEmployeeMaster, normalizedId)
                ?? TryGetNameFromDict(Program.PreviousEmployeeMaster, empId)
                ?? TryGetNameFromDict(Program.PreviousEmployeeMaster, normalizedId)
                ?? TryGetNameFromDict(CurrentGTNData, empId)
                ?? TryGetNameFromDict(CurrentGTNData, normalizedId);

            return name ?? "";
        }

        private static string TryGetNameFromDict(Dictionary<string, Dictionary<string, string>> source, string key)
        {
            if (source == null || string.IsNullOrEmpty(key) || !source.ContainsKey(key))
                return null;

            var fields = source[key];
            string[] exactKeys = { "Name", "Employee Name", "Emp Name", "EmpName", "EmployeeName", "Full Name" };
            foreach (string candidate in exactKeys)
            {
                var match = fields.Keys.FirstOrDefault(k => Program.ShrinkString(k) == Program.ShrinkString(candidate));
                if (match != null && !string.IsNullOrWhiteSpace(fields[match]))
                    return fields[match].Trim();
            }

            string first = GetFieldByShrinkKey(fields, "empfirstname") ?? GetFieldByShrinkKey(fields, "firstname");
            string middle = GetFieldByShrinkKey(fields, "empmiddlename") ?? GetFieldByShrinkKey(fields, "middlename");
            string last = GetFieldByShrinkKey(fields, "emplastname") ?? GetFieldByShrinkKey(fields, "lastname") ?? GetFieldByShrinkKey(fields, "surname");

            var parts = new[] { first, middle, last }.Where(p => !string.IsNullOrWhiteSpace(p)).ToArray();
            return parts.Length > 0 ? string.Join(" ", parts) : null;
        }

        private static string GetFieldByShrinkKey(Dictionary<string, string> fields, string shrinkKey)
        {
            var match = fields.Keys.FirstOrDefault(k => Program.ShrinkString(k) == shrinkKey);
            return match != null ? fields[match]?.Trim() : null;
        }

        private static Dictionary<string, int> GetSheetHeaderLookup(ExcelWorksheet sheet)
        {
            var lookup = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
            if (sheet == null || sheet.Dimension == null)
                return lookup;

            for (int c = 1; c <= sheet.Dimension.End.Column; c++)
            {
                string key = Program.ShrinkString(sheet.Cells[1, c].Text);
                if (!string.IsNullOrEmpty(key) && !lookup.ContainsKey(key))
                    lookup[key] = c;
            }
            return lookup;
        }

        private static string GetCellByHeader(ExcelWorksheet sheet, int row, Dictionary<string, int> headers, params string[] candidates)
        {
            foreach (string candidate in candidates)
            {
                string key = Program.ShrinkString(candidate);
                if (headers.TryGetValue(key, out int col))
                {
                    string val = sheet.Cells[row, col].Text.Trim();
                    if (!string.IsNullOrWhiteSpace(val))
                        return val;
                }
            }
            return "";
        }

        private static string ResolveNameFromSheet(ExcelWorksheet sheet, int row, Dictionary<string, int> headers)
        {
            string full = GetCellByHeader(sheet, row, headers, "Name", "Employee Name", "Emp Name", "EmployeeName", "Full Name");
            if (!string.IsNullOrWhiteSpace(full))
                return full;

            string first = GetCellByHeader(sheet, row, headers, "EmpFirstName", "First Name");
            string middle = GetCellByHeader(sheet, row, headers, "EmpMiddleName", "Middle Name");
            string last = GetCellByHeader(sheet, row, headers, "EmpLastName", "Last Name", "Surname");
            var parts = new[] { first, middle, last }.Where(p => !string.IsNullOrWhiteSpace(p)).ToArray();
            return parts.Length > 0 ? string.Join(" ", parts) : "";
        }

        private static string BuildEmployeeSummary(ExcelWorksheet sheet, int row, Dictionary<string, int> headers, bool isRemoval)
        {
            var items = new List<string>();
            if (isRemoval)
            {
                string resigned = GetCellByHeader(sheet, row, headers, "ResignedDate", "InActiveFrom");
                string reason = GetCellByHeader(sheet, row, headers, "LeftReason");
                string status = GetCellByHeader(sheet, row, headers, "StatusDesc", "PayrollCode Description");
                string desig = GetCellByHeader(sheet, row, headers, "Designation");
                if (!string.IsNullOrWhiteSpace(resigned)) items.Add("Resigned: " + resigned);
                if (!string.IsNullOrWhiteSpace(reason)) items.Add("Reason: " + reason);
                if (!string.IsNullOrWhiteSpace(status)) items.Add("Status: " + status);
                if (!string.IsNullOrWhiteSpace(desig)) items.Add("Designation: " + desig);
            }
            else
            {
                string joined = GetCellByHeader(sheet, row, headers, "JoinedOn");
                string desig = GetCellByHeader(sheet, row, headers, "Designation");
                string loc = GetCellByHeader(sheet, row, headers, "Location Description", "State Name");
                string ctc = GetCellByHeader(sheet, row, headers, "CTC");
                if (!string.IsNullOrWhiteSpace(joined)) items.Add("Joined: " + joined);
                if (!string.IsNullOrWhiteSpace(desig)) items.Add("Designation: " + desig);
                if (!string.IsNullOrWhiteSpace(loc)) items.Add("Location: " + loc);
                if (!string.IsNullOrWhiteSpace(ctc)) items.Add("CTC: " + ctc);
            }
            return items.Count > 0 ? string.Join(" | ", items) : (isRemoval ? "Present in Previous Master" : "Added in Current Master");
        }
        public static string ReplaceAmountPlaceholders(string formula, string empId)
        {
            if (string.IsNullOrWhiteSpace(formula) || !formula.Contains("amount("))
                return formula;

            var matches = Regex.Matches(formula, @"amount\((.*?)\)");

            foreach (Match match in matches)
            {
                string fullMatch = match.Value;                 // e.g., amount(001 Basic Salary)
                string innerKey = match.Groups[1].Value.Trim(); // e.g., 001 Basic Salary
                string replacementValue = "0";                  // default fallback

                if (Program.CurrentEmployeeMaster != null && Program.CurrentEmployeeMaster.ContainsKey(empId))
                {
                    var innerDict = Program.CurrentEmployeeMaster[empId];

                    if (innerDict.ContainsKey(innerKey))
                    {
                        replacementValue = innerDict[innerKey];

                        if (!double.TryParse(replacementValue, out _))
                        {
                            Program.Log($"HRID: {empId} has invalid numeric value '{replacementValue}' for key '{innerKey}'.");
                            replacementValue = "0";
                        }
                    }
                    else
                    {
                        Program.Log($"HRID: {empId} does not contain key '{innerKey}' in EmployeeMaster.");
                    }
                }
                else
                {
                    Program.Log($"HRID: {empId} not found in EmployeeMaster.");
                }

                formula = formula.Replace(fullMatch, replacementValue);
            }
            Program.Log(formula);
            return formula;
        }
        //-----------------------------------------
        // GENERATE NEW MASTER
        //-----------------------------------------

        public static void GenerateNewMaster()
        {
            try
            {
                string prevMaster = Program.previousMasterFile;
                string currMaster = Program.currentMasterFile;

                string outputMaster = Path.Combine(Program.runFolder, "New_Master.xlsx");

                using (var prevPkg = new ExcelPackage(new FileInfo(prevMaster)))
                using (var currPkg = new ExcelPackage(new FileInfo(currMaster)))
                using (var newPkg = new ExcelPackage())
                {
                    var prevSheet = prevPkg.Workbook.Worksheets[0];
                    var currSheet = currPkg.Workbook.Worksheets[0];

                    var newSheet = newPkg.Workbook.Worksheets.Add("New Master");

                    int prevRows = prevSheet.Dimension.End.Row;
                    int currRows = currSheet.Dimension.End.Row;
                    int cols = currSheet.Dimension.End.Column;
                    var prevHeaders = GetSheetHeaderLookup(prevSheet);
                    var currHeaders = GetSheetHeaderLookup(currSheet);

                    //-------------------------------------
                    // LOAD PREVIOUS MASTER INTO DICTIONARY
                    //-------------------------------------

                    Dictionary<string, Dictionary<int, string>> prevData =
                        new Dictionary<string, Dictionary<int, string>>();

                    for (int r = 2; r <= prevRows; r++)
                    {
                        string empId = Program.NormalizeId(prevSheet.Cells[r, 1].Text);

                        if (string.IsNullOrEmpty(empId))
                            continue;

                        prevData[empId] = new Dictionary<int, string>();

                        for (int c = 1; c <= cols; c++)
                            prevData[empId][c] = prevSheet.Cells[r, c].Text.Trim();
                    }

                    //-------------------------------------
                    // HEADER COPY
                    //-------------------------------------

                    for (int c = 1; c <= cols; c++)
                        newSheet.Cells[1, c].Value = currSheet.Cells[1, c].Text;

                    int newRow = 2;

                    //-------------------------------------
                    // PROCESS CURRENT MASTER
                    //-------------------------------------

                    for (int r = 2; r <= currRows; r++)
                    {
                        string empId = Program.NormalizeId(currSheet.Cells[r, 1].Text);

                        if (string.IsNullOrEmpty(empId))
                            continue;

                        bool isNewEmployee = !prevData.ContainsKey(empId);
                        string empName = ResolveNameFromSheet(currSheet, r, currHeaders);

                        if (isNewEmployee)
                        {
                            newjoiners.Add(empId);
                            MasterHighlightRecords.Add(new MasterHighlightRecord
                            {
                                ChangeType = "New Joiner (Added)",
                                EmployeeId = empId,
                                EmployeeName = empName,
                                ColumnName = "(New Employee Record)",
                                PreviousValue = "(Not in Previous Master)",
                                CurrentValue = BuildEmployeeSummary(currSheet, r, currHeaders, isRemoval: false)
                            });
                        }

                        for (int c = 1; c <= cols; c++)
                        {
                            string currValue = currSheet.Cells[r, c].Text.Trim();

                            newSheet.Cells[newRow, c].Value = currValue;

                            if (isNewEmployee)
                            {
                                newSheet.Cells[newRow, c].Style.Fill.PatternType =
                                    OfficeOpenXml.Style.ExcelFillStyle.Solid;

                                newSheet.Cells[newRow, c].Style.Fill.BackgroundColor
                                    .SetColor(System.Drawing.Color.LightGreen);
                            }
                            else
                            {
                                string prevValue = prevData[empId].ContainsKey(c) ? prevData[empId][c] : "";

                                if (Program.ShrinkString(prevValue) != Program.ShrinkString(currValue))
                                {
                                    // Red → Value changed
                                    newSheet.Cells[newRow, c].Style.Fill.PatternType =
                                        OfficeOpenXml.Style.ExcelFillStyle.Solid;

                                    newSheet.Cells[newRow, c].Style.Fill.BackgroundColor
                                        .SetColor(System.Drawing.Color.Red);
                                    string columnName = currSheet.Cells[1, c].Text.Trim();

                                    if (IsAgeOrExperienceColumn(columnName))
                                    {
                                        SkippedAgeExperienceCount++;
                                        if (!string.IsNullOrWhiteSpace(columnName))
                                            SkippedAgeExperienceColumns.Add(columnName);
                                    }
                                    else
                                    {
                                        // Initialize column
                                        if (!MasterChanges.ContainsKey(columnName))
                                            MasterChanges[columnName] = new Dictionary<string, string>();

                                        // Store empId → NEW value
                                        MasterChanges[columnName][empId] = currValue;

                                        MasterHighlightRecords.Add(new MasterHighlightRecord
                                        {
                                            ChangeType = "Field Value Changed",
                                            EmployeeId = empId,
                                            EmployeeName = empName,
                                            ColumnName = columnName,
                                            PreviousValue = prevValue,
                                            CurrentValue = currValue
                                        });
                                    }
                                }
                            }
                        }

                        newRow++;
                    }

                    //-------------------------------------
                    // CHECK REMOVED EMPLOYEES
                    //-------------------------------------

                    for (int r = 2; r <= prevRows; r++)
                    {
                        string empId = Program.NormalizeId(prevSheet.Cells[r, 1].Text);
                        if (string.IsNullOrEmpty(empId))
                            continue;

                        bool existsInCurrent = false;

                        for (int cr = 2; cr <= currRows; cr++)
                        {
                            if (Program.NormalizeId(currSheet.Cells[cr, 1].Text) == empId)
                            {
                                existsInCurrent = true;
                                break;
                            }
                        }

                        if (!existsInCurrent)
                        {
                            string empName = ResolveNameFromSheet(prevSheet, r, prevHeaders);
                            MasterHighlightRecords.Add(new MasterHighlightRecord
                            {
                                ChangeType = "Removed Employee",
                                EmployeeId = empId,
                                EmployeeName = empName,
                                ColumnName = "(Removed from Current Master)",
                                PreviousValue = BuildEmployeeSummary(prevSheet, r, prevHeaders, isRemoval: true),
                                CurrentValue = "(Not in Current Master)"
                            });

                            for (int c = 1; c <= cols; c++)
                            {
                                newSheet.Cells[newRow, c].Value =
                                    prevSheet.Cells[r, c].Text;

                                // RED → Removed employee
                                newSheet.Cells[newRow, c].Style.Fill.PatternType =
                                    OfficeOpenXml.Style.ExcelFillStyle.Solid;

                                newSheet.Cells[newRow, c].Style.Fill.BackgroundColor
                                    .SetColor(System.Drawing.Color.LightCoral);
                            }

                            newRow++;
                        }
                    }

                    newSheet.Cells.AutoFitColumns();

                    newPkg.SaveAs(new FileInfo(outputMaster));
                }

                Console.WriteLine("New Master saved : " + outputMaster);
            }
            catch (Exception ex)
            {
                Program.Log("GenerateNewMaster Error : " + ex.Message);
                throw;
            }
        }

        //-----------------------------------------
        // LOAD MASTER DATA
        //-----------------------------------------

        public static void LoadMasterData()
        {
            try
            {
                string masterFile = Path.Combine(Program.runFolder, "New_Master.xlsx");

                using (var package = new ExcelPackage(new FileInfo(masterFile)))
                {
                    var sheet = package.Workbook.Worksheets[0];

                    int rows = sheet.Dimension.End.Row;
                    int cols = sheet.Dimension.End.Column;
                    MasterIdHeader = sheet.Cells[1, 1].Text.Trim();

                    for (int r = 2; r <= rows; r++)
                    {
                        string empId = Program.NormalizeId(sheet.Cells[r, 1].Text);

                        if (string.IsNullOrEmpty(empId))
                            continue;

                        if (!MasterData.ContainsKey(empId))
                            MasterData[empId] = new Dictionary<string, string>();

                        for (int c = 2; c <= cols; c++)
                        {
                            string column = sheet.Cells[1, c].Text.Trim();
                            string value = sheet.Cells[r, c].Text.Trim();

                            MasterData[empId][column] = value;
                        }
                    }
                }

                Console.WriteLine("Master Loaded : " + MasterData.Count);
            }
            catch (Exception ex)
            {
                Program.Log("LoadMasterData Error : " + ex.Message);
                throw;
            }
        }

        //-----------------------------------------
        // LOAD GTN DATA
        //-----------------------------------------

        public static void LoadGTNData()
        {
            try
            {
                //string gtnFile = Directory.GetFiles(sourceFolder, "*gtn*.xlsx").First();
                using (var package = new ExcelPackage(new FileInfo(Program.gtnFile)))
                {
                    var sheet = package.Workbook.Worksheets[0];

                    int rows = sheet.Dimension.End.Row;
                    int cols = sheet.Dimension.End.Column;

                    for (int r = 3; r <= rows; r++)
                    {
                        string empId = sheet.Cells[r, 1].Text.Trim();

                        if (!CurrentGTNData.ContainsKey(empId))
                            CurrentGTNData[empId] = new Dictionary<string, string>();

                        for (int c = 2; c <= cols; c++)
                        {
                            string column = sheet.Cells[2, c].Text.Trim();
                            string value = sheet.Cells[r, c].Text.Trim();

                            CurrentGTNData[empId][column] = value;
                        }
                    }
                }

                Console.WriteLine("GTN Loaded : " + CurrentGTNData.Count);
            }
            catch (Exception ex)
            {
                Program.Log("LoadGTNData Error : " + ex.Message);
            }
        }

        //-----------------------------------------
        // COMPARE
        //-----------------------------------------

        private static string NormalizeComparisonValue(string masterColumnName, string value)
        {
            if (value == null) return "";
            string result = value;
            string colLower = (masterColumnName ?? "").ToLowerInvariant();
            if (colLower.Contains("marital"))
            {
                result = result.Replace("Bachelor", "B")
                               .Replace("Married", "M")
                               .Replace("Widowed", "W")
                               .Replace("Spinster", "B");
            }
            if (colLower.Contains("bank"))
            {
                result = result.ToLower()
                               .Replace("pvt", "")
                               .Replace("ltd", "")
                               .Replace("branch", "");
            }
            return result;
        }

        private static string DescribeMissingMandatory(string masterValue, string inputValue, string masterColumnName, string inputSheetName)
        {
            bool masterBlank = string.IsNullOrWhiteSpace(masterValue);
            bool inputBlank = string.IsNullOrWhiteSpace(inputValue);
            string where = (masterBlank && inputBlank)
                ? "both Master and '" + inputSheetName + "'"
                : (masterBlank ? "Current Master" : "Input sheet '" + inputSheetName + "'");
            return $"Mandatory field '{masterColumnName}' is blank in {where}. Check the Query Sheet and obtain/update the required value before payroll sign-off.";
        }

        public static void CompareInputWithMasterColumns(string masterColumnName, string inputSheetName, string inputColumnName, bool isMandatory = false)
        {
            try
            {
                string inputFile = Program.payrollInputFile;
                if (string.IsNullOrWhiteSpace(inputFile) || !File.Exists(inputFile))
                {
                    Program.Log("Column comparison skipped: payroll input file is not set or does not exist.");
                    return;
                }

                Dictionary<string, string> inputTracker = new Dictionary<string, string>();
                using (var inputPackage = new ExcelPackage(new FileInfo(inputFile)))
                {
                    var inputSheet = inputPackage.Workbook.Worksheets
                        .FirstOrDefault(sheet => Program.ShrinkString(sheet.Name) == Program.ShrinkString(inputSheetName));
                    if (inputSheet == null || inputSheet.Dimension == null)
                    {
                        Program.Log("Column comparison skipped: input sheet '" + inputSheetName + "' is missing or empty in " + Path.GetFileName(inputFile) + ".");
                        return;
                    }

                    // Check row 1 first, then rows below row 1 if not found in row 1.
                    var (headerRow, inputCol, matchCount) = FindInputColumnHeader(inputSheet, inputColumnName);
                    if (matchCount > 1)
                        throw new InvalidDataException("Input header '" + inputColumnName + "' occurs more than once in row " + headerRow + " on sheet '" + inputSheetName + "'.");
                    if (inputCol < 1 || inputCol > inputSheet.Dimension.End.Column)
                    {
                        Program.Log("Column comparison skipped: input column '" + inputColumnName + "' was not found on sheet '" + inputSheetName + "'.");
                        return;
                    }

                    if (headerRow > 1)
                        Program.Log("Sheet '" + inputSheetName + "': input header '" + inputColumnName + "' found below row 1 (at row " + headerRow + ", column " + inputCol + ").");

                    int lastRow = inputSheet.Dimension.End.Row;
                    int idCol = FindEmployeeIdColumn(inputSheet, headerRow);

                    for (int r = headerRow + 1; r <= lastRow; r++)
                    {
                        string empId = Program.NormalizeId(inputSheet.Cells[r, idCol].Text);

                        if (string.IsNullOrEmpty(empId))
                            continue;

                        string inputValue = inputSheet.Cells[r, inputCol].Text.Trim();
                        inputTracker[empId] = inputValue;
                        string annotationMasterValue = "Not exist";
                        bool isMatch = false;
                        if (MasterData.ContainsKey(empId))
                        {
                            string masterKey = MasterData[empId].Keys
                                .FirstOrDefault(key => Program.ShrinkString(key) == Program.ShrinkString(masterColumnName));
                            if (masterKey != null)
                            {
                                string masterValue = MasterData[empId][masterKey];
                                annotationMasterValue = masterValue;
                                string comparisonMasterValue = NormalizeComparisonValue(masterColumnName, masterValue);
                                string comparisonInputValue = NormalizeComparisonValue(masterColumnName, inputValue);

                                bool mandatoryValueMissing = isMandatory &&
                                    (string.IsNullOrWhiteSpace(comparisonMasterValue) || string.IsNullOrWhiteSpace(comparisonInputValue));
                                isMatch = !mandatoryValueMissing && Program.ShrinkString(comparisonMasterValue) == Program.ShrinkString(comparisonInputValue);
                                if (mandatoryValueMissing)
                                {
                                    string diff = $"{empId} | {masterColumnName} | Master:{comparisonMasterValue} | Input:{comparisonInputValue} | MandatoryValueMissing";
                                    AddDifference(
                                        diff,
                                        "High",
                                        "Mandatory Field Missing",
                                        empId,
                                        masterColumnName,
                                        inputSheetName,
                                        string.IsNullOrWhiteSpace(masterValue) ? "(Blank)" : masterValue,
                                        string.IsNullOrWhiteSpace(inputValue) ? "(Blank)" : inputValue,
                                        "Mandatory Blank",
                                        DescribeMissingMandatory(comparisonMasterValue, comparisonInputValue, masterColumnName, inputSheetName));
                                }
                                else if (!isMatch)
                                {
                                    string diff = $"{empId} | {masterColumnName} | Master:{comparisonMasterValue} | Input:{comparisonInputValue} | Sheet:{inputSheetName}";
                                    string action = $"Compare '{inputColumnName}' in '{inputSheetName}' ('{(string.IsNullOrWhiteSpace(inputValue) ? "(Blank)" : inputValue)}') against Current Master '{masterColumnName}' ('{(string.IsNullOrWhiteSpace(masterValue) ? "(Blank)" : masterValue)}'). Confirm which source is authoritative and update Master or Input.";
                                    AddDifference(
                                        diff,
                                        "High",
                                        "Input vs Master Mismatch",
                                        empId,
                                        masterColumnName,
                                        inputSheetName,
                                        string.IsNullOrWhiteSpace(masterValue) ? "(Blank)" : masterValue,
                                        string.IsNullOrWhiteSpace(inputValue) ? "(Blank)" : inputValue,
                                        "Value Mismatch",
                                        action);
                                }
                            }
                            else if (isMandatory)
                            {
                                string diff = $"{empId} | {masterColumnName} | Master:Not exist | Input:{inputValue} | MandatoryValueMissing";
                                AddDifference(
                                    diff,
                                    "High",
                                    "Mandatory Field Missing",
                                    empId,
                                    masterColumnName,
                                    inputSheetName,
                                    "(Column Missing in Master)",
                                    string.IsNullOrWhiteSpace(inputValue) ? "(Blank)" : inputValue,
                                    "Missing in Master",
                                    $"Mandatory column '{masterColumnName}' was not found for this employee in Master. Check Master export/column mapping and Query Sheet.");
                            }
                        }
                        else
                        {
                            string suffix = isMandatory
                                ? " | MandatoryValueMissing"
                                : " | Sheet:" + inputSheetName;
                            string diff = $"{empId} | {masterColumnName} | Master:Not exist | Input:{inputValue}" + suffix;
                            AddDifference(
                                diff,
                                "High",
                                isMandatory ? "Mandatory Field Missing" : "Input vs Master Mismatch",
                                empId,
                                masterColumnName,
                                inputSheetName,
                                "(Employee Not in Master)",
                                string.IsNullOrWhiteSpace(inputValue) ? "(Blank)" : inputValue,
                                "Employee Missing in Master",
                                $"Employee exists in '{inputSheetName}' ('{inputColumnName}') but is missing from Current Master. Verify if employee should be added to Master or removed from Input.");
                        }
                        ComparisonAnnotations.Add(new ComparisonAnnotation
                        {
                            EmpId = empId,
                            SheetName = inputSheetName,
                            InputColumnName = inputColumnName,
                            MasterColumnName = masterColumnName,
                            HeaderRow = headerRow,
                            InputColumn = inputCol,
                            InputRow = r,
                            MasterValue = annotationMasterValue,
                            IsMatch = isMatch
                        });
                    }
                    //-------------------------------------
                    // MASTER CHANGE vs INPUT VALIDATION
                    //-------------------------------------

                    if (MasterChanges.ContainsKey(masterColumnName))
                    {
                        var changedEmployees = MasterChanges[masterColumnName];

                        foreach (var emp in changedEmployees)
                        {
                            string empId = emp.Key;
                            string masterChangedValue = emp.Value;

                            // 🔴 CASE 1: EmpId NOT present in input
                            if (!inputTracker.ContainsKey(empId))
                            {
                                string diff = $"{empId} | {masterColumnName} |Master:{masterChangedValue}  | Changed in Master but NOT present in Input";
                                AddDifference(
                                    diff,
                                    "Medium",
                                    "Master Change Missing in Input",
                                    empId,
                                    masterColumnName,
                                    inputSheetName,
                                    string.IsNullOrWhiteSpace(masterChangedValue) ? "(Blank)" : masterChangedValue,
                                    $"(Not on '{inputSheetName}')",
                                    "Changed in Master Only",
                                    $"'{masterColumnName}' changed in Current Master vs previous month (now '{masterChangedValue}'), but Employee {empId} is absent from '{inputSheetName}'. Confirm this Master update was authorized (HR/email/ticket) or missed in Payroll Input.");
                            }
                            else
                            {
                                string inputValue = inputTracker[empId];
                                string normalizedMaster = NormalizeComparisonValue(masterColumnName, masterChangedValue);
                                string normalizedInput = NormalizeComparisonValue(masterColumnName, inputValue);

                                // 🔴 CASE 2: Value NOT updated in input
                                if (Program.ShrinkString(normalizedInput) != Program.ShrinkString(normalizedMaster))
                                {
                                    string diff = $"{empId} | {masterColumnName} | Master:{masterChangedValue}  |  Input:{inputValue} |Master change NOT matched in Input";
                                    //Differences.Add(diff);
                                }
                            }
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                Program.Log("Column comparison error for Master='" + masterColumnName + "', Sheet='" + inputSheetName + "', Input='" + inputColumnName + "': " + ex);
                throw;
            }
        }

        public static void SavePayrollInputWithComparisons()
        {
            try
            {
                string copiedInputFile = Path.Combine(Program.runFolder, Path.GetFileName(Program.payrollInputFile));
                File.Copy(Program.payrollInputFile, copiedInputFile, true);
                if (ComparisonAnnotations.Count == 0)
                    Program.Log("No comparison annotations were collected; the copied payroll workbook will not receive master/status columns.");

                using (var package = new ExcelPackage(new FileInfo(copiedInputFile)))
                {
                    var annotationsBySheet = ComparisonAnnotations
                        .GroupBy(a => a.SheetName, StringComparer.OrdinalIgnoreCase);

                    foreach (var sheetGroup in annotationsBySheet)
                    {
                        var sheet = package.Workbook.Worksheets
                            .FirstOrDefault(w => Program.ShrinkString(w.Name) == Program.ShrinkString(sheetGroup.Key));
                        if (sheet == null)
                        {
                            Program.Log("Sheet '" + sheetGroup.Key + "' was not found in the copied payroll workbook; comparison columns were not written for it.");
                            continue;
                        }

                        var comparisonGroups = sheetGroup
                            .GroupBy(a => new { a.InputColumn, a.InputColumnName, a.MasterColumnName })
                            .OrderBy(group => group.Key.InputColumn);
                        var insertedPairsByOriginalColumn = new Dictionary<int, int>();

                        foreach (var comparisonGroup in comparisonGroups)
                        {
                            var rows = comparisonGroup.ToList();
                            int originalInputColumn = comparisonGroup.Key.InputColumn;
                            int sameColumnPairIndex = insertedPairsByOriginalColumn.ContainsKey(originalInputColumn)
                                ? insertedPairsByOriginalColumn[originalInputColumn]
                                : 0;

                            // Work from original column indices, not header text. Header names
                            // can repeat on a worksheet, and inserted pairs shift later columns.
                            int columnsInsertedBeforeCurrent = insertedPairsByOriginalColumn
                                .Where(pair => pair.Key < originalInputColumn)
                                .Sum(pair => pair.Value * 2);
                            int currentInputColumn = originalInputColumn + columnsInsertedBeforeCurrent;

                            int masterValueColumn = currentInputColumn + 1 + (sameColumnPairIndex * 2);
                            int statusColumn = masterValueColumn + 1;

                            // Insert one pair per compared field, then populate that pair for every employee row.
                            sheet.InsertColumn(masterValueColumn, 1);
                            sheet.InsertColumn(statusColumn, 1);

                            int headerRow = rows[0].HeaderRow > 0 ? rows[0].HeaderRow : 1;
                            sheet.Cells[headerRow, masterValueColumn].Value = comparisonGroup.Key.MasterColumnName + " Master Value";
                            sheet.Cells[headerRow, statusColumn].Value = comparisonGroup.Key.MasterColumnName + " True/False";

                            foreach (var comparison in rows)
                            {
                                sheet.Cells[comparison.InputRow, masterValueColumn].Value = comparison.MasterValue;

                                // Status column in the payroll input copy only: simple formula, e.g. =E2=F2
                                string inputRef = ExcelCellBase.GetAddress(comparison.InputRow, currentInputColumn);
                                string masterRef = ExcelCellBase.GetAddress(comparison.InputRow, masterValueColumn);
                                sheet.Cells[comparison.InputRow, statusColumn].Formula = inputRef + "=" + masterRef;
                            }

                            insertedPairsByOriginalColumn[originalInputColumn] = sameColumnPairIndex + 1;
                        }
                    }

                    foreach (var sheet in package.Workbook.Worksheets)
                    {
                        if (sheet.Dimension != null)
                            sheet.Cells[sheet.Dimension.Address].AutoFitColumns();
                    }

                    package.Save();
                }
                Program.Log("Saved payroll comparison columns to " + copiedInputFile + ". Annotation rows: " + ComparisonAnnotations.Count + ".");
            }
            catch (Exception ex)
            {
                Program.Log("Save Payroll Input With Comparisons Error : " + ex.Message);
                throw;
            }
        }


    }
}
