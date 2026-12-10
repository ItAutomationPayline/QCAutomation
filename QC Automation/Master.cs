using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text.RegularExpressions;
using Antlr.Runtime;
using OfficeOpenXml;

namespace QC_Automation
{
    public class Master
    {
        public static string basePath = AppDomain.CurrentDomain.BaseDirectory;
        public static string sourceFolder = Path.Combine(basePath, "Input");
        public static string OutputClientFolder = Path.Combine(basePath, "Input");

        public static List<string> Differences = new List<string>();

        public class ComparisonAnnotation
        {
            public string SheetName { get; set; }
            public string InputColumnName { get; set; }
            public string MasterColumnName { get; set; }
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

        // Finds the employee-id column by header name (master's id header first, then common
        // names). Falls back to column B, which the old code assumed for every sheet.
        public static int FindEmployeeIdColumn(ExcelWorksheet sheet)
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
                    if (Program.ShrinkString(sheet.Cells[1, c].Text) == name)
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

            if (loggedIdColumns.Add(sheet.Name))
                Program.Log("Sheet '" + sheet.Name + "': employee id read from column " + found +
                            " ('" + sheet.Cells[1, found].Text + "')" +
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

                        for (int c = 1; c <= cols; c++)
                        {
                            string currValue = currSheet.Cells[r, c].Text.Trim();

                            newSheet.Cells[newRow, c].Value = currValue;

                            if (isNewEmployee)
                            {
                                newjoiners.Add(empId);
                                newSheet.Cells[newRow, c].Style.Fill.PatternType =
                                    OfficeOpenXml.Style.ExcelFillStyle.Solid;

                                newSheet.Cells[newRow, c].Style.Fill.BackgroundColor
                                    .SetColor(System.Drawing.Color.LightGreen);
                            }
                            else
                            {
                                string prevValue = prevData[empId][c];

                                if (Program.ShrinkString(prevValue) != Program.ShrinkString(currValue))
                                {
                                    // Red → Value changed
                                    newSheet.Cells[newRow, c].Style.Fill.PatternType =
                                        OfficeOpenXml.Style.ExcelFillStyle.Solid;

                                    newSheet.Cells[newRow, c].Style.Fill.BackgroundColor
                                        .SetColor(System.Drawing.Color.Red);
                                    string columnName = currSheet.Cells[1, c].Text.Trim();

                                    // Initialize column
                                    if (!MasterChanges.ContainsKey(columnName))
                                        MasterChanges[columnName] = new Dictionary<string, string>();

                                    // Store empId → NEW value
                                    MasterChanges[columnName][empId] = currValue;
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

                    // Configured input fields are worksheet headers. Searching the whole sheet
                    // can accidentally match a data value and return an unrelated column.
                    var matchingColumns = Enumerable.Range(1, inputSheet.Dimension.End.Column)
                        .Where(column => Program.ShrinkString(inputSheet.Cells[1, column].Text) == Program.ShrinkString(inputColumnName))
                        .ToList();
                    if (matchingColumns.Count > 1)
                        throw new InvalidDataException("Input header '" + inputColumnName + "' occurs more than once on sheet '" + inputSheetName + "'.");
                    int inputCol = matchingColumns.Count == 1 ? matchingColumns[0] : -1;
                    if (inputCol < 1 || inputCol > inputSheet.Dimension.End.Column)
                    {
                        Program.Log("Column comparison skipped: input column '" + inputColumnName + "' was not found on sheet '" + inputSheetName + "'.");
                        return;
                    }

                    int lastRow = inputSheet.Dimension.End.Row;
                    int idCol = FindEmployeeIdColumn(inputSheet);

                    for (int r = 2; r <= lastRow; r++)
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
                                string comparisonMasterValue = masterValue;
                                string comparisonInputValue = inputValue;
                                if (masterColumnName.ToLower().Contains("marital"))
                                {
                                    comparisonMasterValue = comparisonMasterValue.Replace("Bachelor", "B");
                                    comparisonMasterValue = comparisonMasterValue.Replace("Married", "M");
                                    comparisonMasterValue = comparisonMasterValue.Replace("Widowed", "W");
                                    comparisonMasterValue = comparisonMasterValue.Replace("Spinster", "B");
                                }
                                if (masterColumnName.ToLower().Contains("bank"))
                                {
                                    comparisonMasterValue = comparisonMasterValue.ToLower().Replace("pvt", "");
                                    comparisonMasterValue = comparisonMasterValue.ToLower().Replace("ltd", "");
                                    comparisonMasterValue = comparisonMasterValue.ToLower().Replace("branch", "");
                                    comparisonInputValue = comparisonInputValue.ToLower().Replace("pvt", "");
                                    comparisonInputValue = comparisonInputValue.ToLower().Replace("ltd", "");
                                    comparisonInputValue = comparisonInputValue.ToLower().Replace("branch", "");
                                }
                                bool mandatoryValueMissing = isMandatory &&
                                    (string.IsNullOrWhiteSpace(comparisonMasterValue) || string.IsNullOrWhiteSpace(comparisonInputValue));
                                isMatch = !mandatoryValueMissing && Program.ShrinkString(comparisonMasterValue) == Program.ShrinkString(comparisonInputValue);
                                if (mandatoryValueMissing)
                                {
                                    string diff = $"{empId} | {masterColumnName} | Master:{comparisonMasterValue} | Input:{comparisonInputValue} | MandatoryValueMissing";
                                    Differences.Add(diff);
                                }
                                else if (!isMatch)
                                {
                                    string diff = $"{empId} | {masterColumnName} | Master:{comparisonMasterValue} | Input:{comparisonInputValue} | Sheet:{inputSheetName}";
                                    Differences.Add(diff);
                                }
                            }
                            else if (isMandatory)
                            {
                                string diff = $"{empId} | {masterColumnName} | Master:Not exist | Input:{inputValue} | MandatoryValueMissing";
                                Differences.Add(diff);
                            }
                        }
                        else
                        {
                            string suffix = isMandatory
                                ? " | MandatoryValueMissing"
                                : " | Sheet:" + inputSheetName;
                            string diff = $"{empId} | {masterColumnName} | Master:Not exist | Input:{inputValue}" + suffix;
                            Differences.Add(diff);
                        }
                        ComparisonAnnotations.Add(new ComparisonAnnotation
                        {
                            SheetName = inputSheetName,
                            InputColumnName = inputColumnName,
                            MasterColumnName = masterColumnName,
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

                            // Normalize master value
                            string normalizedMaster = masterChangedValue;

                            if (masterColumnName.ToLower().Contains("marital"))
                            {
                                normalizedMaster = normalizedMaster.Replace("Bachelor", "B")
                                                                   .Replace("Married", "M")
                                                                   .Replace("Widowed", "W")
                                                                   .Replace("Spinster", "B");
                            }

                            if (masterColumnName.ToLower().Contains("bank"))
                            {
                                normalizedMaster = normalizedMaster.ToLower().Replace("pvt", "").Replace("ltd", "").Replace("branch", "");
                            }

                            // 🔴 CASE 1: EmpId NOT present in input
                            if (!inputTracker.ContainsKey(empId))
                            {
                                string diff = $"{empId} | {masterColumnName} |Master:{masterChangedValue}  | Changed in Master but NOT present in Input";
                                Differences.Add(diff);
                            }
                            else
                            {
                                string inputValue = inputTracker[empId];
                                string normalizedInput = inputValue;

                                // Apply same normalization to input
                                if (masterColumnName.ToLower().Contains("marital"))
                                {
                                    normalizedInput = normalizedInput.Replace("Bachelor", "B")
                                                                     .Replace("Married", "M")
                                                                     .Replace("Widowed", "W")
                                                                     .Replace("Spinster", "B");
                                }

                                if (masterColumnName.ToLower().Contains("bank"))
                                {
                                    normalizedInput = normalizedInput.ToLower().Replace("pvt", "").Replace("ltd", "").Replace("branch", "");
                                }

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

                            sheet.Cells[1, masterValueColumn].Value = comparisonGroup.Key.MasterColumnName + " Master Value";
                            sheet.Cells[1, statusColumn].Value = comparisonGroup.Key.MasterColumnName + " True/False";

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
