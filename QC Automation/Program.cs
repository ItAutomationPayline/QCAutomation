using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Linq;
using OfficeOpenXml;

namespace QC_Automation
{
    public class Program
    {
        public static string basePath = AppDomain.CurrentDomain.BaseDirectory;
        public static Dictionary<string, Dictionary<string, string>> PreviousEmployeeMaster = new Dictionary<string, Dictionary<string, string>>();
        public static Dictionary<string, Dictionary<string, string>> CurrentEmployeeMaster = new Dictionary<string, Dictionary<string, string>>();
        public static string inputFolder = Path.Combine(basePath, "Input");
        public static string outputRoot = Path.Combine(basePath, "Output");
        public static string payrollInputFile;
        public static string previousMasterFile;
        public static string currentMasterFile;
        public static string gtnFile;
        public static string configFile;
        public static string columnComparisonConfigFile;
        public static string runFolder;
        public static string clientName;
        public static int previousmonthdays;
        public static int currentmonthdays;
        private static string FindMonthlyInputFile(string fileType, int year, int month)
        {
            string monthName = new DateTime(year, month, 1).ToString("MMMM", System.Globalization.CultureInfo.InvariantCulture);
            string match = Directory.GetFiles(inputFolder, "*.xlsx")
                .Where(f =>
                {
                    string name = Path.GetFileNameWithoutExtension(f);
                    return name.IndexOf(fileType, StringComparison.OrdinalIgnoreCase) >= 0 &&
                           name.IndexOf(monthName, StringComparison.OrdinalIgnoreCase) >= 0 &&
                           name.IndexOf(year.ToString(), StringComparison.OrdinalIgnoreCase) >= 0;
                })
                .SingleOrDefault();

            if (match == null)
                throw new FileNotFoundException("Could not find exactly one " + fileType + " file for " + monthName + " " + year + " in " + inputFolder);

            return match;
        }

        private static (int year, int month) GetPreviousMonth(int year, int month)
        {
            DateTime previous = new DateTime(year, month, 1).AddMonths(-1);
            return (previous.Year, previous.Month);
        }

        public static void FetchPreviousEmployeeMaster()
        {
            string empmaster = previousMasterFile;
       
            using (var package = new ExcelPackage(new FileInfo(empmaster)))
            {
                var worksheet = package.Workbook.Worksheets[0];
                int endRow = worksheet.Dimension.End.Row;
                int endCol = worksheet.Dimension.End.Column;

                for (int row = 2; row <= endRow; row++) // skip header row
                {
                    string outerKey = worksheet.Cells[row, 1].Text;
                    if (string.IsNullOrWhiteSpace(outerKey))
                        continue;
                    var innerDict = new Dictionary<string, string>();
                    for (int col = 2; col <= endCol; col++) // from column 2 onward
                    {
                        string header = worksheet.Cells[1, col].Text;
                        string value = worksheet.Cells[row, col].Text;
                        innerDict[header] = value;
                    }
                     PreviousEmployeeMaster[outerKey] = innerDict;
                }
            }
        }
        public static void FetchCurrentEmployeeMaster()
        {
            string empmaster = currentMasterFile;
            using (var package = new ExcelPackage(new FileInfo(empmaster)))
            {
                var worksheet = package.Workbook.Worksheets[0];
                int endRow = worksheet.Dimension.End.Row;
                int endCol = worksheet.Dimension.End.Column;

                for (int row = 2; row <= endRow; row++) // skip header row
                {
                    string outerKey = worksheet.Cells[row, 1].Text;
                    if (string.IsNullOrWhiteSpace(outerKey))
                        continue;
                    var innerDict = new Dictionary<string, string>();
                    for (int col = 2; col <= endCol; col++) // from column 2 onward
                    {
                        string header = worksheet.Cells[1, col].Text;
                        string value = worksheet.Cells[row, col].Text;
                        innerDict[header] = value;
                    }
                    CurrentEmployeeMaster[outerKey] = innerDict;
                }
            }
        }
        public static void Main(string[] args)
        {
            try
            {
                Console.WriteLine("Drop files in INPUT folder and press ENTER");
                Console.ReadLine();
                LocateFiles();
                Console.WriteLine("Payroll month : " + GetPayrollMonthLabel());
                Console.WriteLine("Previous month : " + GetPreviousPayrollMonthLabel());
                PrepareClientFolder(payrollInputFile);
                //-----------------------------------
                // GENERATE MASTER
                //-----------------------------------
                FetchPreviousEmployeeMaster();
                FetchCurrentEmployeeMaster();
                Master.GenerateNewMaster();
                //-----------------------------------
                // LOAD DATA
                //-----------------------------------
                Master.LoadMasterData();
                Master.LoadGTNData();
                //-----------------------------------
                // COMPARE
                //-----------------------------------
                previousmonthdays = GetPreviousMonthTotalDays();
                currentmonthdays = GetCurrentMonthTotalDays();
                RunConfiguredColumnComparisons();
                Variable.CompareVariableWithGTN(payrollInputFile);
                NewCTC.CompareNewCTCWithMaster(payrollInputFile);
                //------------------------------------
                // OUTPUT
                //------------------------------------

                SaveOutput();

                Console.WriteLine("Automation Completed");
                Console.WriteLine("Output Folder : " + runFolder);

                Console.ReadLine();
            }
            catch (Exception ex)
            {
                Log("Main Error : " + ex.Message);
                Console.WriteLine("The application stopped because of the error above. Press ENTER to close.");
                Console.ReadLine();
            }
        }

        private class ColumnMapping
        {
            public int ConfigRow;
            public string MasterName;
            public string SheetName;
            public string InputName;
            public bool IsMandatory;
        }

        private static void RunConfiguredColumnComparisons()
        {
            columnComparisonConfigFile = FindColumnComparisonConfig();
            using (var configPackage = new ExcelPackage(new FileInfo(columnComparisonConfigFile)))
            {
                var configSheet = configPackage.Workbook.Worksheets
                    .FirstOrDefault(sheet => ShrinkString(sheet.Name) == ShrinkString("Column Comparison"));
                if (configSheet == null || configSheet.Dimension == null)
                    throw new InvalidDataException("The config workbook must contain a non-empty 'Column Comparison' sheet.");

                int headerRow, masterColumn, inputSheet, inputColumn;
                if (!TryFindComparisonHeaders(configSheet, out headerRow, out masterColumn, out inputSheet, out inputColumn))
                    throw new InvalidDataException("'Column Comparison' must have headers: Master Column name, Input Sheet name, Input Column name.");
                int mandatoryColumn = FindHeaderColumn(configSheet, headerRow, "Mandatory");

                var masterHeaders = new HashSet<string>(
                    Master.MasterData.Values.SelectMany(values => values.Keys).Select(key => ShrinkString(key)));

                //-----------------------------------
                // 1) READ + VALIDATE EVERY CONFIG ROW FIRST
                //    (all problems are reported together instead of stopping at the first one)
                //-----------------------------------
                var mappings = new List<ColumnMapping>();
                var problems = new List<string>();
                var seen = new HashSet<string>();

                using (var inputPackage = new ExcelPackage(new FileInfo(payrollInputFile)))
                {
                    for (int row = headerRow + 1; row <= configSheet.Dimension.End.Row; row++)
                    {
                        string masterName = configSheet.Cells[row, masterColumn].Text.Trim();
                        string sheetName = configSheet.Cells[row, inputSheet].Text.Trim();
                        string inputName = configSheet.Cells[row, inputColumn].Text.Trim();
                        bool isMandatory = mandatoryColumn > 0 && IsEnabled(configSheet.Cells[row, mandatoryColumn].Text);

                        if (string.IsNullOrWhiteSpace(masterName) && string.IsNullOrWhiteSpace(sheetName) && string.IsNullOrWhiteSpace(inputName))
                            continue;
                        if (string.IsNullOrWhiteSpace(masterName) || string.IsNullOrWhiteSpace(sheetName) || string.IsNullOrWhiteSpace(inputName))
                        {
                            problems.Add("Row " + row + ": incomplete entry. Fill Master Column name, Input Sheet name and Input Column name.");
                            continue;
                        }

                        string key = ShrinkString(masterName) + "|" + ShrinkString(sheetName) + "|" + ShrinkString(inputName);
                        if (!seen.Add(key))
                        {
                            Log("Column Comparison row " + row + " duplicates an earlier row and was ignored: " + masterName + " / " + sheetName + " / " + inputName);
                            continue;
                        }

                        int problemsBefore = problems.Count;

                        if (!masterHeaders.Contains(ShrinkString(masterName)))
                            problems.Add("Row " + row + ": master column '" + masterName + "' was not found in the current master.");

                        string wantedSheet = ShrinkString(sheetName);
                        var inputWorksheet = inputPackage.Workbook.Worksheets
                            .FirstOrDefault(sheet => ShrinkString(sheet.Name) == wantedSheet);
                        if (inputWorksheet == null || inputWorksheet.Dimension == null)
                            problems.Add("Row " + row + ": input sheet '" + sheetName + "' was not found (or is empty) in " + Path.GetFileName(payrollInputFile) + ".");
                        else
                        {
                            string wantedHeader = ShrinkString(inputName);
                            int headerMatches = Enumerable.Range(1, inputWorksheet.Dimension.End.Column)
                                .Count(column => ShrinkString(inputWorksheet.Cells[1, column].Text) == wantedHeader);
                            if (headerMatches == 0)
                                problems.Add("Row " + row + ": input column '" + inputName + "' is not a header in row 1 of sheet '" + sheetName + "'.");
                            else if (headerMatches > 1)
                                problems.Add("Row " + row + ": input column '" + inputName + "' appears more than once in row 1 of sheet '" + sheetName + "'.");
                        }

                        if (problems.Count == problemsBefore)
                            mappings.Add(new ColumnMapping { ConfigRow = row, MasterName = masterName, SheetName = sheetName, InputName = inputName, IsMandatory = isMandatory });
                    }
                }

                if (problems.Count > 0)
                    throw new InvalidDataException(
                        "The 'Column Comparison' sheet in " + Path.GetFileName(columnComparisonConfigFile) + " has problems:" +
                        Environment.NewLine + " - " + string.Join(Environment.NewLine + " - ", problems));
                if (mappings.Count == 0)
                    throw new InvalidDataException("The 'Column Comparison' sheet has headers but no mappings. Add one mapping per row beneath the headers.");

                //-----------------------------------
                // 2) RUN EVERY MAPPING
                //-----------------------------------
                foreach (var mapping in mappings)
                {
                    int annotationCountBefore = Master.ComparisonAnnotations.Count;
                    Master.CompareInputWithMasterColumns(mapping.MasterName, mapping.SheetName, mapping.InputName, mapping.IsMandatory);
                    int addedAnnotations = Master.ComparisonAnnotations.Count - annotationCountBefore;
                    if (addedAnnotations == 0)
                        Log("WARNING - column comparison produced no rows (config row " + mapping.ConfigRow + "): Master='" + mapping.MasterName + "', Sheet='" + mapping.SheetName + "', Input='" + mapping.InputName + "'. Check that the sheet has employee ids and data below row 1.");
                    else
                        Log("Column comparison loaded " + addedAnnotations + " rows (config row " + mapping.ConfigRow + "): Master='" + mapping.MasterName + "', Sheet='" + mapping.SheetName + "', Input='" + mapping.InputName + "'.");
                }

                Log("Column comparison finished: " + mappings.Count + " mapping(s) processed from " + Path.GetFileName(columnComparisonConfigFile) + ".");
                if (Master.ComparisonAnnotations.Count == 0)
                    throw new InvalidDataException("No employee rows were compared. Check that the configured input sheets contain employee ids and data beneath the row 1 headers.");
            }
        }

        // Config files of the detected client: <Output>\<client>\ first, then Input\ and the app folder as a fallback.
        private static string FindColumnComparisonConfig()
        {
            var folders = new List<string>();
            if (!string.IsNullOrWhiteSpace(Master.OutputClientFolder))
                folders.Add(Master.OutputClientFolder);
            folders.Add(inputFolder);
            folders.Add(basePath);

            var searched = new List<string>();
            foreach (string folder in folders.Where(f => Directory.Exists(f)).Distinct(StringComparer.OrdinalIgnoreCase))
            {
                searched.Add(folder);
                var matching = GetConfigCandidates(folder).Where(WorkbookHasColumnComparisonSheet).ToList();
                if (matching.Count == 0)
                    continue;

                string chosen = matching.FirstOrDefault(path =>
                    Path.GetFileNameWithoutExtension(path).Equals("Config", StringComparison.OrdinalIgnoreCase));
                if (chosen == null && matching.Count == 1)
                    chosen = matching[0];
                if (chosen == null)
                    throw new InvalidDataException("Multiple config workbooks in '" + folder + "' contain a 'Column Comparison' sheet (" +
                        string.Join(", ", matching.Select(path => Path.GetFileName(path))) + "). Keep one, or name the intended workbook 'Config.xlsx'.");

                if (!string.Equals(folder, Master.OutputClientFolder, StringComparison.OrdinalIgnoreCase))
                    Console.WriteLine("WARNING: no config with a 'Column Comparison' sheet in client folder '" + Master.OutputClientFolder + "'. Falling back to a config in '" + folder + "'.");
                Console.WriteLine("Using Column Comparison config : " + chosen);
                return chosen;
            }

            throw new FileNotFoundException(
                "Could not find an Excel config workbook containing a 'Column Comparison' sheet in " +
                string.Join(" or ", searched) + ".");
        }

        // Config workbook of the detected client (used by the variable-pay steps). Client folder only.
        public static string FindClientConfigFile()
        {
            string folder = Master.OutputClientFolder;
            if (string.IsNullOrWhiteSpace(folder) || !Directory.Exists(folder))
                return null;
            return GetConfigCandidates(folder).FirstOrDefault();
        }

        // *.xlsx files whose name contains "config" (or "column comparison"); Excel's ~$ lock files are ignored.
        private static List<string> GetConfigCandidates(string folder)
        {
            return Directory.GetFiles(folder, "*.xlsx", SearchOption.TopDirectoryOnly)
                .Where(path =>
                {
                    string name = Path.GetFileNameWithoutExtension(path);
                    if (name.StartsWith("~$"))
                        return false;
                    return name.IndexOf("config", StringComparison.OrdinalIgnoreCase) >= 0 ||
                           ShrinkString(name).IndexOf("columncomparison", StringComparison.Ordinal) >= 0;
                })
                .OrderBy(path =>
                {
                    string name = Path.GetFileNameWithoutExtension(path);
                    if (name.Equals("Config", StringComparison.OrdinalIgnoreCase)) return 0;
                    if (name.StartsWith("Config", StringComparison.OrdinalIgnoreCase)) return 1;
                    return 2;
                })
                .ThenBy(path => path, StringComparer.OrdinalIgnoreCase)
                .ToList();
        }

        private static bool WorkbookHasColumnComparisonSheet(string path)
        {
            try
            {
                using (var package = new ExcelPackage(new FileInfo(path)))
                    return package.Workbook.Worksheets
                        .Any(sheet => ShrinkString(sheet.Name) == ShrinkString("Column Comparison"));
            }
            catch (Exception ex)
            {
                // Do not skip it silently - that would make a different config get picked.
                throw new InvalidDataException("Could not open config workbook '" + path + "'. If it is open in Excel, close it and run again. " + ex.Message, ex);
            }
        }

        // The header row may not be row 1 (e.g. a title above it), so look in the first 10 rows.
        private static bool TryFindComparisonHeaders(ExcelWorksheet worksheet, out int headerRow, out int masterColumn, out int inputSheet, out int inputColumn)
        {
            int lastRow = Math.Min(worksheet.Dimension.End.Row, 10);
            for (int row = 1; row <= lastRow; row++)
            {
                masterColumn = FindHeaderColumn(worksheet, row, "Master Column name");
                inputSheet = FindHeaderColumn(worksheet, row, "Input Sheet name");
                inputColumn = FindHeaderColumn(worksheet, row, "Input Column name");
                if (masterColumn > 0 && inputSheet > 0 && inputColumn > 0)
                {
                    headerRow = row;
                    return true;
                }
            }
            headerRow = masterColumn = inputSheet = inputColumn = -1;
            return false;
        }

        private static int FindHeaderColumn(ExcelWorksheet worksheet, int row, string headerName)
        {
            for (int column = 1; column <= worksheet.Dimension.End.Column; column++)
            {
                if (ShrinkString(worksheet.Cells[row, column].Text) == ShrinkString(headerName))
                    return column;
            }
            return -1;
        }

        private static bool IsEnabled(string value)
        {
            string normalized = ShrinkString(value);
            return normalized == "yes" || normalized == "true" || normalized == "1" || normalized == "mandatory";
        }

        //-----------------------------------
        // LOCATE FILES
        //-----------------------------------

        public static void LocateFiles()
        {
            payrollInputFile = Directory.GetFiles(inputFolder, "*Payroll_Data*.xlsx").First();
            var (year, month) = ExtractYearMonthFromFileName(Path.GetFileName(payrollInputFile));
            var (previousYear, previousMonth) = GetPreviousMonth(year, month);
            previousMasterFile = FindMonthlyInputFile("master", previousYear, previousMonth);
            currentMasterFile = FindMonthlyInputFile("master", year, month);
            gtnFile = FindMonthlyInputFile("gtn", year, month);

            Console.WriteLine("Using Payroll Data : " + Path.GetFileName(payrollInputFile));
            Console.WriteLine("Using Previous Master (" + GetPreviousPayrollMonthLabel() + ") : " + Path.GetFileName(previousMasterFile));
            Console.WriteLine("Using Current Master (" + GetPayrollMonthLabel() + ") : " + Path.GetFileName(currentMasterFile));
            Console.WriteLine("Using Current Month GTN (" + GetPayrollMonthLabel() + ") : " + Path.GetFileName(gtnFile));
        }

        public static string GetPayrollMonthLabel()
        {
            var (year, month) = ExtractYearMonthFromFileName(Path.GetFileName(payrollInputFile));
            return new DateTime(year, month, 1).ToString("MMMM yyyy", System.Globalization.CultureInfo.InvariantCulture);
        }

        public static string GetPreviousPayrollMonthLabel()
        {
            var (year, month) = ExtractYearMonthFromFileName(Path.GetFileName(payrollInputFile));
            var (previousYear, previousMonth) = GetPreviousMonth(year, month);
            return new DateTime(previousYear, previousMonth, 1).ToString("MMMM yyyy", System.Globalization.CultureInfo.InvariantCulture);
        }

        //-----------------------------------
        // PREPARE CLIENT FOLDER
        //-----------------------------------

        public static void PrepareClientFolder(string inputFile)
        {
            string filename = Path.GetFileName(inputFile).ToLower();
            string formattedDate = DateTime.Now.ToString("yyyyMMdd");

            if (!Directory.Exists(outputRoot))
                throw new DirectoryNotFoundException("Output folder not found: " + outputRoot + ". Create Output\\<ClientName>\\ and put the client's Config.xlsx in it.");

            // Every client folder whose name appears in the payroll file name is a candidate;
            // the longest (most specific) name wins, so "abc def" beats "abc".
            string bestMatch = null;
            foreach (string dir in Directory.GetDirectories(outputRoot))
            {
                string folderName = Path.GetFileName(dir);
                string folderLower = folderName.ToLower();

                bool isMatch;
                if (!folderLower.Contains(" "))
                {
                    // Case 1: Folder name without spaces
                    isMatch = filename.Contains(folderLower);
                }
                else
                {
                    // Case 2: Folder name WITH spaces - every word must be in the file name
                    isMatch = folderLower
                        .Split(new[] { ' ' }, StringSplitOptions.RemoveEmptyEntries)
                        .All(part => filename.Contains(part));
                }

                if (isMatch && (bestMatch == null || folderName.Length > bestMatch.Length))
                    bestMatch = folderName;
            }

            if (bestMatch == null)
                throw new DirectoryNotFoundException("No client folder under '" + outputRoot + "' matches the payroll file name '" +
                    Path.GetFileName(inputFile) + "'. Create Output\\<ClientName>\\ (name must appear in the file name) and put the client's Config.xlsx in it.");

            clientName = bestMatch;
            Master.OutputClientFolder = Path.Combine(outputRoot, clientName);
            runFolder = Path.Combine(outputRoot, clientName, formattedDate + " " + clientName);
            Directory.CreateDirectory(runFolder);

            Console.WriteLine("Client Detected : " + clientName);
            Console.WriteLine("Output Folder Created : " + runFolder);
        }

        //-----------------------------------
        /// SAVE OUTPUT
        //-----------------------------------

        public static void SaveOutput()
        {
            string outputFile = Path.Combine(runFolder, clientName+" QA_Output.xlsx");

            using (var package = new OfficeOpenXml.ExcelPackage())
            {
                var ws = package.Workbook.Worksheets.Add("QA Differences");

                ws.Cells[1, 1].Value = "Employee Number";
                ws.Cells[1, 2].Value = "Element";
                ws.Cells[1, 3].Value = "Master/GTN Value";
                ws.Cells[1, 4].Value = "Input Value";
                ws.Cells[1, 5].Value = "Difference";
                ws.Cells[1, 6].Value = "Comment";

                int row = 2;

                foreach (var item in Master.Differences)
                {
                    var parts = item.Split('|');

                    if (parts.Length < 4)
                    {
                        ws.Cells[row, 1].Value = item;
                        ws.Cells[row, 6].Value = "Unparsed difference";
                        row++;
                        continue;
                    }

                    ws.Cells[row, 1].Value = parts[0].Trim();
                    ws.Cells[row, 2].Value = parts[1].Trim();
                    ws.Cells[row, 3].Value = parts[2].Replace("Master:", "").Trim();
                    ws.Cells[row, 4].Value = parts[3].Replace("Input:", "").Trim();
                    ws.Cells[row, 5].Value = "False";
                    bool mandatoryMissing = parts.Any(part => ShrinkString(part).Contains("mandatoryvaluemissing"));
                    ws.Cells[row, 6].Value = mandatoryMissing
                        ? "Kindly check the querysheet as it is mandatory value which is not present in input/master."
                        : (parts.Length > 4 ? "Value mismatch - " + parts[4].Trim() : "Value mismatch");

                    row++;
                }

                ws.Cells.AutoFitColumns();

                package.SaveAs(new FileInfo(outputFile));
            }

            Master.SavePayrollInputWithComparisons();
        }
        public static (int year, int month) ExtractYearMonthFromFileName(string fileName)
        {
            string nameWithoutExtension = Path.GetFileNameWithoutExtension(fileName);
            string[] parts = nameWithoutExtension.Split('_');

            // Find index of "Payroll_Data"
            int payrollIndex = Array.FindIndex(parts, p => p.Equals("Payroll", StringComparison.OrdinalIgnoreCase));

            if (payrollIndex < 2)
                throw new Exception("Invalid file name format");

            // Date is just before "Payroll"
            string datePart = parts[payrollIndex - 1];

            // Month is before date
            string monthName = parts[payrollIndex - 2];

            int year = int.Parse(datePart.Substring(0, 4));

            int month = DateTime.ParseExact(
                monthName,
                "MMMM",
                System.Globalization.CultureInfo.InvariantCulture
            ).Month;

            return (year, month);
        }
        //-----------------------------------------
        // UTILITIES
        //-----------------------------------------

        public static string ShrinkString(string input)
        {
            if (input == null) return "";

            // Drop ALL whitespace (spaces, tabs, line breaks, non-breaking spaces) and invisible
            // characters so headers/sheet names copied from Excel or emails still match.
            return new string(input
                .Where(c => !char.IsWhiteSpace(c) && c != '\u00A0' && c != '\u200B' && c != '\uFEFF')
                .ToArray()).ToLowerInvariant();
        }

        // Employee ids read as text: trim, and strip only a trailing ".0" (e.g. "1001.0" -> "1001").
        public static string NormalizeId(string id)
        {
            if (id == null) return "";
            return System.Text.RegularExpressions.Regex.Replace(id.Trim(), @"\.0+$", "");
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
                var sheet = package.Workbook.Worksheets[getSheetNumber(filepath, sheetName)];

                int rows = sheet.Dimension.End.Row;
                int cols = sheet.Dimension.End.Column;

                for (int r = 1; r <= rows; r++)
                {
                    for (int c = 1; c <= cols; c++)
                    {
                        string sheettext = sheet.Cells[r, c].Text.Replace("Partner Pay Element Short Code", "Pay Element Short Code");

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
            Console.WriteLine("{0} : {1}", DateTime.Now, message ?? string.Empty);
        }
        public static int GetCurrentMonthTotalDays()
        {
            var (year, month) = Program.ExtractYearMonthFromFileName(Path.GetFileName(Program.payrollInputFile));
            //Program.currentmonthdays = DateTime.DaysInMonth(year, month);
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
            //Program.previousmonthdays=DateTime.DaysInMonth(year, month);
            return DateTime.DaysInMonth(year, month);
        }
    }
}
