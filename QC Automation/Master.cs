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

        public static Dictionary<string, Dictionary<string, string>> MasterData
            = new Dictionary<string, Dictionary<string, string>>();
        public static HashSet<string> newjoiners=new HashSet<string>();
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
                            Log($"HRID: {empId} has invalid numeric value '{replacementValue}' for key '{innerKey}'.");
                            replacementValue = "0";
                        }
                    }
                    else
                    {
                        Log($"HRID: {empId} does not contain key '{innerKey}' in EmployeeMaster.");
                    }
                }
                else
                {
                    Log($"HRID: {empId} not found in EmployeeMaster.");
                }

                formula = formula.Replace(fullMatch, replacementValue);
            }
            Log(formula);
            return formula;
        }
        //-----------------------------------------
        // GENERATE NEW MASTER
        //-----------------------------------------
        public static int GetCurrentMonthTotalDays()
        {
            var (year, month) = Program.ExtractYearMonthFromFileName(Path.GetFileName(Program.payrollInputFile));
            return DateTime.DaysInMonth(year, month);
        }
        public static int GetPreviousMonthTotalDays()
        {
            var (year, month) = Program.ExtractYearMonthFromFileName(Path.GetFileName(Program.payrollInputFile));

            if (month == 1)
            {
                month = 12;
                year -= 1;
            }
            else
            {
                month -= 1;
            }

            return DateTime.DaysInMonth(year, month);
        }
        public static void GenerateNewMaster()
        {
            try
            {
                string prevMaster = Directory.GetFiles(sourceFolder, "*.xlsx")
                    .Where(f => f.ToLower().Contains("master") && f.ToLower().Contains("previous")).FirstOrDefault();

                string currMaster = Directory.GetFiles(sourceFolder, "*.xlsx")
                    .Where(f => f.ToLower().Contains("master") && f.ToLower().Contains("current")).FirstOrDefault();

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
                        string empId = prevSheet.Cells[r, 1].Text.Trim().Replace(".0", "");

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
                        string empId = currSheet.Cells[r, 1].Text.Trim().Replace(".0", "");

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

                                if (ShrinkString(prevValue) != ShrinkString(currValue))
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
                        string empId = prevSheet.Cells[r, 1].Text.Trim().Replace(".0", "");

                        bool existsInCurrent = false;

                        for (int cr = 2; cr <= currRows; cr++)
                        {
                            if (currSheet.Cells[cr, 1].Text.Trim().Replace(".0", "") == empId)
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
                Log("GenerateNewMaster Error : " + ex.Message);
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

                    for (int r = 2; r <= rows; r++)
                    {
                        string empId = sheet.Cells[r, 1].Text.Trim();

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
                Log("LoadMasterData Error : " + ex.Message);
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
                string gtnFile = Directory.GetFiles(sourceFolder, "*.xlsx")
                   .Where(f => f.ToLower().Contains("gtn") && f.ToLower().Contains("gtn")).FirstOrDefault();
                using (var package = new ExcelPackage(new FileInfo(gtnFile)))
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
                Log("LoadGTNData Error : " + ex.Message);
            }
        }

        //-----------------------------------------
        // COMPARE
        //-----------------------------------------

        public static void CompareInputWithMasterColumns(string masterColumnName, string inputSheetName, string inputColumnName)
        {
            try
            {
                string inputFile = Directory.GetFiles(sourceFolder, "*Payroll_Data*.xlsx")
                    .OrderByDescending(f => new FileInfo(f).CreationTime)
                    .First();
                Dictionary<string, string> inputTracker = new Dictionary<string, string>();
                using (var inputPackage = new ExcelPackage(new FileInfo(inputFile)))
                {
                    var inputSheet = inputPackage.Workbook.Worksheets[getSheetNumber(inputFile, inputSheetName)];

                    int inputCol = getColumnNumber(inputFile, inputSheetName, inputColumnName);
                    int lastRow = inputSheet.Dimension.End.Row;

                    for (int r = 2; r <= lastRow; r++)
                    {
                        string empId = inputSheet.Cells[r, 2].Text.Trim();

                        if (string.IsNullOrEmpty(empId))
                            continue;

                        string inputValue = inputSheet.Cells[r, inputCol].Text.Trim();
                        inputTracker[empId] = inputValue;
                        if (MasterData.ContainsKey(empId))
                        {
                            if (MasterData[empId].ContainsKey(masterColumnName))
                            {
                                string masterValue = MasterData[empId][masterColumnName];
                                if (masterColumnName.ToLower().Contains("marital"))
                                {
                                    masterValue = masterValue.Replace("Bachelor", "B");
                                    masterValue = masterValue.Replace("Married", "M");
                                    masterValue = masterValue.Replace("Widowed", "W");
                                    masterValue = masterValue.Replace("Spinster", "B");
                                }
                                if (masterColumnName.ToLower().Contains("bank"))
                                {
                                    masterValue = masterValue.ToLower().Replace("pvt", "");
                                    masterValue = masterValue.ToLower().Replace("ltd", "");
                                    masterValue = masterValue.ToLower().Replace("branch", "");
                                    inputValue = inputValue.ToLower().Replace("pvt", "");
                                    inputValue = inputValue.ToLower().Replace("ltd", "");
                                    inputValue = inputValue.ToLower().Replace("branch", "");
                                }
                                if (ShrinkString(masterValue) != ShrinkString(inputValue))
                                {
                                    string diff = $"{empId} | {masterColumnName} | Master:{masterValue} | Input:{inputValue} | Sheet:{inputSheetName}";
                                    Differences.Add(diff);
                                }
                            }
                        }
                        else
                        {
                            string diff = $"{empId} | {masterColumnName} | Master:Not exist | Input:{inputValue} | Sheet:{inputSheetName}";
                            Differences.Add(diff);
                        }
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
                                if (ShrinkString(normalizedInput) != ShrinkString(normalizedMaster))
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
                Log("Compare Error : " + ex.Message +masterColumnName + inputSheetName + inputColumnName);
            }
        }

        //-----------------------------------------
        // UTILITIES
        //-----------------------------------------

        public static string ShrinkString(string input)
        {
            if (input == null) return "";

            return input.ToLower().Trim().Replace(" ", "");
        }
        public static int getSheetNumber(string filepath, string worksheetname)
        {
            try
            {
                worksheetname = ShrinkString(worksheetname);

                using (var package = new ExcelPackage(new FileInfo(filepath)))
                {
                    int worksheetCount = package.Workbook.Worksheets.Count;

                    for (int i = 0; i < worksheetCount; i++)
                    {
                        string temp = ShrinkString(package.Workbook.Worksheets[i].Name);

                        if (temp.Equals(worksheetname))
                            return i;
                    }

                    Log(worksheetname + " sheet was not found in " + Path.GetFileName(filepath));
                    return 0;
                }
            }
            catch (Exception e)
            {
                Log("getSheetNumber Error : " + e.Message);
                throw;
            }
        }
        public static int getColumnNumber(string filepath, string sheetName, string columnName)
        {
            
            columnName = ShrinkString(columnName);

            using (var package = new ExcelPackage(new FileInfo(filepath)))
            {
                var sheet = package.Workbook.Worksheets[getSheetNumber(filepath,sheetName)];

                int rows = sheet.Dimension.End.Row;
                int cols = sheet.Dimension.End.Column;

                for (int r = 1; r <= rows; r++)
                {
                    for (int c = 1; c <= cols; c++)
                    {
                        string sheettext = sheet.Cells[r, c].Text.Replace("Partner Pay Element Short Code","Pay Element Short Code");

                        if (ShrinkString(sheettext) == columnName)
                            return c;
                    }
                }
            }

            return -1;
        }

        //-----------------------------------------
        // LOG
        //-----------------------------------------

        public static void Log(string message)
        {
            try
            {
                string logFile = Path.Combine(Program.runFolder,
                    DateTime.Now.ToString("dd_MM_yyyy") + "_QA.log");

                File.AppendAllText(logFile,
                    $"{DateTime.Now} : {message}{Environment.NewLine}");
            }
            catch
            {
                Console.WriteLine("Logging failed.");
            }
        }
    }
}