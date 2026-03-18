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

        public static Dictionary<string, Dictionary<string, string>> CurrentGTNData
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

                if (Program.PreviousEmployeeMaster != null && Program.PreviousEmployeeMaster.ContainsKey(empId))
                {
                    var innerDict = Program.PreviousEmployeeMaster[empId];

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
        public static int GetPreviousMonthTotalDays()
        {
            DateTime today = DateTime.Today;

            // Move to the previous month
            int year = today.Month == 1 ? today.Year - 1 : today.Year;
            int month = today.Month == 1 ? 12 : today.Month - 1;

            // Get total days in that month
            int daysInPreviousMonth = DateTime.DaysInMonth(year, month);

            return daysInPreviousMonth;
        }
       
        public static int GetCurrentMonthTotalDays()
        {
            DateTime today = DateTime.Today;

            // Move to the previous month
            int year = today.Year;
            int month = today.Month ;

            // Get total days in that month
            int daysInPreviousMonth = DateTime.DaysInMonth(year, month);

            return daysInPreviousMonth;
        }
        public static void GenerateNewMaster()
        {
            try
            {
                string prevMaster = Directory.GetFiles(sourceFolder, "*previous*.xlsx").First();
                string currMaster = Directory.GetFiles(sourceFolder, "*current*.xlsx").First();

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
                                // GREEN → New employee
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
                string gtnFile = Directory.GetFiles(sourceFolder, "*gtn*.xlsx").First();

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

        public static void CompareMasterWithInputColumns(string masterColumnName, string inputSheetName, string inputColumnName)
        {
            try
            {
                string inputFile = Directory.GetFiles(sourceFolder, "*Payroll_Data*.xlsx")
                    .OrderByDescending(f => new FileInfo(f).CreationTime)
                    .First();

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