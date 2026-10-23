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
        public static string runFolder;
        public static string clientName;
        public static int previousmonthdays;
        public static int currentmonthdays;
        public static void DeleteColumnFromBothMasters()
        {
            string prevempmaster = Directory.GetFiles(inputFolder, "*.xlsx")
                .Where(f => f.ToLower().Contains("master") && f.ToLower().Contains("previous")).FirstOrDefault();
            string currempmaster = Directory.GetFiles(inputFolder, "*.xlsx")
                .Where(f => f.ToLower().Contains("master") && f.ToLower().Contains("current")).FirstOrDefault();
            using (var package = new ExcelPackage(new FileInfo(prevempmaster)))
            {
                var worksheet = package.Workbook.Worksheets[0];
                // Column AF is column 32 (A=1, B=2, ..., AF=32)
                if (worksheet.Cells[1,32].Text == "BankName")
                {
                    worksheet.DeleteColumn(32);
                    // Save the changes
                    package.Save();
                }
            }
            // Delete column AF from current master
            using (var package = new ExcelPackage(new FileInfo(currempmaster)))
            {
                var worksheet = package.Workbook.Worksheets[0];
                // Column AF is column 32 (A=1, B=2, ..., AF=32)
                if (worksheet.Cells[1, 32].Text == "BankName")
                {
                    worksheet.DeleteColumn(32);
                    // Save the changes
                    package.Save();
                }
            }
        }
        public static void FetchPreviousEmployeeMaster()
        {
            //string[] referencefile = Directory.GetFiles((inputFolder), "*previous*.xlsx");
            string empmaster = Directory.GetFiles(inputFolder, "*.xlsx")
                   .Where(f => f.ToLower().Contains("master") && f.ToLower().Contains("previous")).FirstOrDefault();
       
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
            //string[] referencefile = Directory.GetFiles((inputFolder), "*previous*.xlsx");
            string empmaster = Directory.GetFiles(inputFolder, "*.xlsx")
                 .Where(f => f.ToLower().Contains("master") && f.ToLower().Contains("current")).FirstOrDefault();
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
                PrepareClientFolder(payrollInputFile);
                //-----------------------------------
                // GENERATE MASTER
                //-----------------------------------
                DeleteColumnFromBothMasters();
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
                Master.CompareInputWithMasterColumns("BirthDate", "Joiner and Changes", "Date of Birth");
                Master.CompareInputWithMasterColumns("MaritalStatus", "Joiner and Changes", "Marital Status");
                Master.CompareInputWithMasterColumns("Pension Scheme", "Joiner and Changes", "Employee Pension Scheme");
                Master.CompareInputWithMasterColumns("PANo", "Joiner and Changes", "Permanent Account Number (PAN)");
                Master.CompareInputWithMasterColumns("UAN", "Joiner and Changes", "Universal Account Number (UAN)");
                Master.CompareInputWithMasterColumns("Designation", "Joiner and Changes", "Job Title");
                Master.CompareInputWithMasterColumns("Nationality", "Joiner and Changes", "Nationality");
                Master.CompareInputWithMasterColumns("Gender", "Joiner and Changes ", "Gender");
                Master.CompareInputWithMasterColumns("JoinedOn", "Joiner and Changes", "Payroll Start Date");
                Master.CompareInputWithMasterColumns("Email", "Joiner and Changes", "Email Address");
                Master.CompareInputWithMasterColumns("PRAN", "Joiner and Changes", "PRAN Number");
                using (var p = new ExcelPackage(new FileInfo(payrollInputFile)))
                {
                    bool sheetExists = p.Workbook.Worksheets["Beneficiaries Data"] != null;
                    if (sheetExists)
                    {
                        Master.CompareInputWithMasterColumns("BankName", "Beneficiaries Data", "Bank Name");
                        Master.CompareInputWithMasterColumns("NameAsPerBank", "Beneficiaries Data", "Beneficiary Name");
                        Master.CompareInputWithMasterColumns("IFSC", "Beneficiaries Data", "Sort Code");
                        Master.CompareInputWithMasterColumns("AccountNo", "Beneficiaries Data", "Account Number");
                    }
                    
                    sheetExists = p.Workbook.Worksheets["Leavers Data"] != null;
                    if (sheetExists)
                    {
                        Master.CompareInputWithMasterColumns("ResignedDate", "Leavers Data", "Payroll End Date");
                        Master.CompareInputWithMasterColumns("InActiveFrom", "Leavers Data", "Payroll End Date");
                    }
                    sheetExists = p.Workbook.Worksheets["Payments and Deductions"] != null;
                    if (sheetExists)
                    {
                        Master.CompareInputWithMasterColumns("ResignedDate", "Leavers Data", "Payroll End Date");
                    }
                }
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
            }
        }

        //-----------------------------------
        // LOCATE FILES
        //-----------------------------------

        public static void LocateFiles()
        {
            payrollInputFile = Directory.GetFiles(inputFolder, "*Payroll_Data*.xlsx").First();
            previousMasterFile = Directory.GetFiles(inputFolder, "*.xlsx")
                   .Where(f => f.ToLower().Contains("master") && f.ToLower().Contains("previous")).FirstOrDefault();
            currentMasterFile = Directory.GetFiles(inputFolder, "*.xlsx")
                   .Where(f => f.ToLower().Contains("master") && f.ToLower().Contains("current")).FirstOrDefault();
            gtnFile = Directory.GetFiles(inputFolder, "*.xlsx")
                   .Where(f => f.ToLower().Contains("gtn") && f.ToLower().Contains("gtn")).FirstOrDefault();

            Console.WriteLine("Using Payroll Data : " + Path.GetFileName(payrollInputFile));
            Console.WriteLine("Using Previous Master : " + Path.GetFileName(previousMasterFile));
            Console.WriteLine("Using Current Master : " + Path.GetFileName(currentMasterFile));
            Console.WriteLine("Using GTN : " + Path.GetFileName(gtnFile));
        }

        //-----------------------------------
        // PREPARE CLIENT FOLDER
        //-----------------------------------

        public static void PrepareClientFolder(string inputFile)
        {
            string filename = Path.GetFileName(inputFile).ToLower();
            string formattedDate = DateTime.Now.ToString("yyyyMMdd");

            string[] directories = Directory.GetDirectories(outputRoot);

            foreach (string dir in directories)
            {
                string folderName = Path.GetFileName(dir);
                string folderLower = folderName.ToLower();

                // Case 1: Folder name without spaces
                if (!folderLower.Contains(" "))
                {
                    if (filename.Contains(folderLower))
                    {
                        clientName = folderName;

                        Master.OutputClientFolder = Path.Combine(outputRoot, clientName);

                        runFolder = Path.Combine(
                            outputRoot,
                            clientName,
                            formattedDate + " " + clientName);

                        Directory.CreateDirectory(runFolder);

                        Console.WriteLine("Client Detected : " + clientName);
                        Console.WriteLine("Output Folder Created : " + runFolder);

                        break;
                    }
                }
                // Case 2: Folder name WITH spaces
                else
                {
                    string[] parts = folderLower.Split(' ');
                    int matchCount = 0;

                    foreach (string part in parts)
                    {
                        if (filename.Contains(part))
                        {
                            matchCount++;
                        }
                    }

                    if (matchCount == parts.Length)
                    {
                        clientName = folderName;

                        Master.OutputClientFolder = Path.Combine(outputRoot, clientName);

                        runFolder = Path.Combine(
                            outputRoot,
                            clientName,
                            formattedDate + " " + clientName);

                        Directory.CreateDirectory(runFolder);

                        Console.WriteLine("Client Detected : " + clientName);
                        Console.WriteLine("Output Folder Created : " + runFolder);

                        break;
                    }
                }
            }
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

                    ws.Cells[row, 1].Value = parts[0];
                    ws.Cells[row, 2].Value = parts[1];
                    ws.Cells[row, 3].Value = parts[2].Replace("Master:", "");
                    ws.Cells[row, 4].Value = parts[3].Replace("Input:", "");
                    ws.Cells[row, 5].Value = "False";
                    ws.Cells[row, 6].Value = "Value mismatch";

                    row++;
                }

                ws.Cells.AutoFitColumns();

                package.SaveAs(new FileInfo(outputFile));
            }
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