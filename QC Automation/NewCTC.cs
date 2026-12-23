using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading.Tasks;
using System.Windows.Media.Media3D;
using Microsoft.Office.Interop.Excel;
using NCalc;
using OfficeOpenXml;
using static OfficeOpenXml.ExcelErrorValue;

namespace QC_Automation
{
    public class NewCTC
    {
        /// <summary>
        /// Validates a single CTC row for a given employee against the master data.
        /// Handles all formula types: amt(), fixedamount(), fixedfrequencyamount(), and digit constants.
        /// </summary>
        // <param name="empId">Employee HR ID</param>
        // <param name="masterColumn">The master column name being validated</param>
        // <param name="formula">The formula string from the config sheet</param>
        // <param name="paymentData">Payment data dictionary for this employee set</param>
        // <param name="locations">Location lookup dictionary</param>
        private static void RecordCtcMismatch(string empId, string masterColumn, double masterValue, double calculatedValue)
        {
            string legacy = $"{empId} | {masterColumn} | Master:{masterValue} | Input:{calculatedValue}";
            double delta = calculatedValue - masterValue;
            Master.AddDifference(
                legacy,
                "High",
                "CTC / Salary Check",
                empId,
                masterColumn,
                "Payments and Deductions vs Master",
                masterValue.ToString("N2"),
                calculatedValue.ToString("N2"),
                delta.ToString("+0.##;-0.##;0"),
                $"Calculated '{masterColumn}' from 'Payments and Deductions' ({calculatedValue:N2}) differs from Current Master ({masterValue:N2}) by {delta:+0.##;-0.##;0}. Verify salary structure, effective date, or CTC formula in Config.");
        }

        private static void ValidateCTCRow(
            string empId,
            string masterColumn,
            string formula,
            Dictionary<string, Dictionary<string, (double amt, double freqAmt)>> paymentData,
            Dictionary<string, string> locations)
        {
            double calculatedValue = 0;

            //---------------------------------------
            // CASE 1: amt() → NCALC
            //---------------------------------------
            if (formula.ToLower().Contains("amt("))
            {
                try
                {
                    string f = formula.Replace("amt(", "amount(");
                    string converted = Master.ReplaceAmountPlaceholders(f, empId);
                    Expression ex = new Expression(converted);
                    ex.Parameters["previousmonthtotaldays"] = Program.previousmonthdays;
                    ex.Parameters["currentmonthtotaldays"] = Program.currentmonthdays;

                    if (converted.Contains("metrononmetro"))
                    {
                        var parts = Regex.Matches(converted, @"\[(.*?)\]")
                            .Cast<Match>()
                            .Select(m => m.Groups[1].Value)
                            .ToList();

                        if (parts.Count < 3)
                            throw new Exception("Invalid expression format");

                        var cities = parts[0].Split(',').Select(c => c.Trim().ToLower()).ToList();

                        string emploc = "";
                        if (locations.ContainsKey(empId) && locations[empId] != null)
                            emploc = Program.ShrinkString(locations[empId]).ToLower();

                        // Fallback to master location if not in joiner sheet
                        if (emploc == "" && Program.CurrentEmployeeMaster[empId].ContainsKey("Location Description"))
                            emploc = Program.ShrinkString(Program.CurrentEmployeeMaster[empId]["Location Description"]).ToLower();

                        bool isMetro = cities.Any(city => emploc.Contains(city));
                        string finalExpr = isMetro ? parts[1] : parts[2];
                        ex = new Expression(finalExpr);
                    }

                    calculatedValue = Convert.ToDouble(ex.Evaluate());

                    double masterValue = Convert.ToDouble(Program.CurrentEmployeeMaster[empId][masterColumn]);
                    if (Math.Abs(Math.Abs(masterValue) - Math.Abs(calculatedValue)) > 1)
                    {
                        RecordCtcMismatch(empId, masterColumn, masterValue, calculatedValue);
                    }
                }
                catch
                {
                    string legacy = $"{empId}|{masterColumn}|amt() evaluation failed";
                    Master.AddDifference(
                        legacy,
                        "High",
                        "Formula / Config / Lookup Error",
                        empId,
                        masterColumn,
                        "Config CTC Formula",
                        "(Formula Evaluation Failed)",
                        "(Check Config / Master Keys)",
                        "Evaluation Error",
                        $"Could not evaluate CTC formula for '{masterColumn}'. Verify formula syntax in Config ('CTC New' / 'CTC From 1st') and ensure referenced Master columns exist.");
                }
            }

            //---------------------------------------
            // CASE 2: fixedamount(code)
            //---------------------------------------
            else if (formula.ToLower().Contains("fixedamount"))
            {
                string code = ExtractCode(formula);
                calculatedValue = ResolvePaymentAmount(empId, code, paymentData, useFreq: false);

                double masterValue = Convert.ToDouble(Program.CurrentEmployeeMaster[empId][masterColumn]);
                double threshold = masterColumn.ToLower() == "ctc" ? 12 : 1;

                if (Math.Abs(Math.Abs(masterValue) - Math.Abs(calculatedValue)) > threshold)
                {
                    RecordCtcMismatch(empId, masterColumn, masterValue, calculatedValue);
                }
            }

            //---------------------------------------
            // CASE 3: fixedfrequencyamount(code)
            //---------------------------------------
            else if (formula.ToLower().Contains("fixedfrequencyamount"))
            {
                string code = ExtractCode(formula);
                calculatedValue = ResolvePaymentAmount(empId, code, paymentData, useFreq: true);

                double masterValue = Convert.ToDouble(Program.CurrentEmployeeMaster[empId][masterColumn]);
                double threshold = masterColumn.ToLower() == "ctc" ? 12 : 1;

                if (Math.Abs(Math.Abs(masterValue) - Math.Abs(calculatedValue)) > threshold)
                {
                    RecordCtcMismatch(empId, masterColumn, masterValue, calculatedValue);
                }
            }

            //---------------------------------------
            // CASE 4: Constant digit value
            //---------------------------------------
            else if (formula.All(char.IsDigit))
            {
                if (!paymentData.ContainsKey(empId))
                {
                    string legacy = $"{empId}|Input:Employee Missing in Payments";
                    Master.AddDifference(
                        legacy,
                        "High",
                        "CTC / Salary Check",
                        empId,
                        masterColumn,
                        "Payments and Deductions",
                        "(Check Master)",
                        "(Employee Missing in Payments)",
                        "Missing in Payments",
                        $"Employee is a new joiner / revision case for '{masterColumn}' but has no rows in 'Payments and Deductions'. Confirm salary setup in Payroll Input.");
                    return;
                }

                calculatedValue = Convert.ToDouble(formula);
                double masterValue = Convert.ToDouble(Program.CurrentEmployeeMaster[empId][masterColumn]);

                if (Math.Abs(Math.Abs(masterValue) - Math.Abs(calculatedValue)) > 1)
                {
                    RecordCtcMismatch(empId, masterColumn, masterValue, calculatedValue);
                }
            }
        }

        /// <summary>
        /// Resolves the amount for a given employee and pay code from paymentData.
        /// Logs and treats missing employee/code as 0. Returns freqAmt or amt based on useFreq.
        /// </summary>
        private static double ResolvePaymentAmount(
            string empId,
            string code,
            Dictionary<string, Dictionary<string, (double amt, double freqAmt)>> paymentData,
            bool useFreq)
        {
            if (!paymentData.ContainsKey(empId))
            {
                string legacy = $"{empId}|{code}|Input:Employee Missing in Payments (treated as 0)";
                Master.AddDifference(
                    legacy,
                    "High",
                    "CTC / Salary Check",
                    empId,
                    code,
                    "Payments and Deductions",
                    "(Check Master)",
                    "(Employee Missing in Payments - treated as 0)",
                    "Missing in Payments",
                    $"Pay element '{code}' could not be read because Employee {empId} is missing in 'Payments and Deductions' (treated as 0). Check if salary entries were missed.");
                Program.Log($"{empId}|{code}|Employee Missing in Payments → treated as 0");
                return 0;
            }

            string match = paymentData[empId].Keys
                .FirstOrDefault(x => Program.ShrinkString(x) == Program.ShrinkString(code));

            if (match == null)
            {
                Program.Log($"{empId}|{code}|PayElement Missing → treated as 0");
                return 0;
            }

            return useFreq ? paymentData[empId][match].freqAmt : paymentData[empId][match].amt;
        }

        /// <summary>
        /// Normalises formula spacing for operators.
        /// </summary>
        private static string NormaliseFormula(string formula)
        {
            return formula
                .Replace("+", " + ")
                .Replace("-", " - ")
                .Replace("*", " * ")
                .Replace("/", " / ")
                .Replace("||", " || ");
        }

        public static void CompareNewCTCWithMaster(string filePath)
        {
            try
            {
                if (string.IsNullOrWhiteSpace(filePath) || !File.Exists(filePath))
                {
                    Program.Log("CTC comparison skipped: payroll input file path is empty or the file does not exist.");
                    return;
                }

                if (string.IsNullOrWhiteSpace(Program.configFile) || !File.Exists(Program.configFile))
                {
                    if (!string.IsNullOrWhiteSpace(Master.OutputClientFolder) && Directory.Exists(Master.OutputClientFolder))
                    {
                        Program.configFile = Directory.GetFiles(Master.OutputClientFolder, "*config*", SearchOption.TopDirectoryOnly)
                            .FirstOrDefault();
                    }
                }

                if (string.IsNullOrWhiteSpace(Program.configFile) || !File.Exists(Program.configFile))
                {
                    Program.Log("CTC comparison skipped: no config workbook was found in the client output folder, or its path is invalid.");
                    return;
                }

                using (var p = new ExcelPackage(new FileInfo(Program.configFile)))
                {
                    var newSheet = p.Workbook.Worksheets["CTC New"];
                    var fromFirstSheetConfig = p.Workbook.Worksheets["CTC From 1st"];
                    if (newSheet == null || newSheet.Dimension == null)
                        Program.Log("CTC New comparison skipped: sheet 'CTC New' is missing or empty in config file " + Path.GetFileName(Program.configFile) + ".");
                    if (fromFirstSheetConfig == null || fromFirstSheetConfig.Dimension == null)
                        Program.Log("CTC From 1st comparison skipped: sheet 'CTC From 1st' is missing or empty in config file " + Path.GetFileName(Program.configFile) + ".");
                    if ((newSheet == null || newSheet.Dimension == null) &&
                        (fromFirstSheetConfig == null || fromFirstSheetConfig.Dimension == null))
                    {
                        Program.Log("CTC comparison skipped: config file has neither 'CTC New' nor 'CTC From 1st'.");
                        return;
                    }

                    using (var package = new ExcelPackage(new FileInfo(filePath)))
                    {
                        var inputSheet = package.Workbook.Worksheets["Payments and Deductions"];
                        if (inputSheet == null || inputSheet.Dimension == null)
                        {
                            Program.Log("CTC comparison skipped: input sheet 'Payments and Deductions' is missing or empty in " + Path.GetFileName(filePath) + ".");
                            return;
                        }
                        var joinerSheet = package.Workbook.Worksheets
                            .FirstOrDefault(sheet => Program.ShrinkString(sheet.Name) == Program.ShrinkString("Joiner and Changes"));
                        int inputLastRow = inputSheet.Dimension.End.Row;

                        int hridCol = Program.getColumnNumber(filePath, inputSheet.Name, "HR ID");
                        int codeCol = Program.getColumnNumber(filePath, inputSheet.Name, "Pay Element Short Code");
                        int amountCol = Program.getColumnNumber(filePath, inputSheet.Name, "Amount");
                        int freqAmtCol = Program.getColumnNumber(filePath, inputSheet.Name, "Frequency Amount");
                        int startDateCol = Program.getColumnNumber(filePath, inputSheet.Name, "Start Date");
                        if (hridCol < 1 || codeCol < 1 || amountCol < 1 || freqAmtCol < 1 || startDateCol < 1)
                        {
                            Program.Log("CTC comparison skipped: one or more required columns (HR ID, Pay Element Short Code, Amount, Frequency Amount, Start Date) are missing from 'Payments and Deductions'.");
                            return;
                        }

                        //---------------------------------------
                        // BUILD PAYMENT DATA (new joiners)
                        //---------------------------------------
                        var paymentData = new Dictionary<string, Dictionary<string, (double amt, double freqAmt)>>();

                        for (int row = 2; row <= inputLastRow; row++)
                        {
                            string hrid = inputSheet.Cells[row, hridCol].Text.Trim().Replace(".0", "");
                            string code = inputSheet.Cells[row, codeCol].Text.Trim();
                            double amt = inputSheet.Cells[row, amountCol].GetValue<double>();
                            double freqAmt = inputSheet.Cells[row, freqAmtCol].GetValue<double>();

                            if (string.IsNullOrEmpty(hrid)) continue;

                            if (!paymentData.ContainsKey(hrid))
                                paymentData[hrid] = new Dictionary<string, (double, double)>();

                            if (!paymentData[hrid].ContainsKey(code))
                                paymentData[hrid][code] = (0, 0);

                            var existing = paymentData[hrid][code];
                            paymentData[hrid][code] = (existing.amt + amt, existing.freqAmt + freqAmt);
                        }

                        //---------------------------------------
                        // BUILD LOCATIONS DICTIONARY
                        //---------------------------------------
                        var locations = new Dictionary<string, string>();
                        if (joinerSheet != null)
                        {
                            int jHridCol = Program.getColumnNumber(filePath, joinerSheet.Name, "HR ID");
                            int locationCol = Program.getColumnNumber(filePath, joinerSheet.Name, " PT Location");
                            int jcLastRow = joinerSheet.Dimension.End.Row;

                            for (int row = 2; row <= jcLastRow; row++)
                            {
                                string jHrid = joinerSheet.Cells[row, jHridCol].Text;
                                if (!locations.ContainsKey(jHrid))
                                    locations.Add(jHrid, joinerSheet.Cells[row, locationCol].Text);
                            }
                        }
                        #region CTC New
                        if (newSheet != null && newSheet.Dimension != null)
                        {
                            int newLastRow = newSheet.Dimension.End.Row;
                            //---------------------------------------
                            // LOOP NEW JOINERS → CTC New sheet
                            //---------------------------------------
                            foreach (var empId in Master.newjoiners)
                            {
                                if (!Program.CurrentEmployeeMaster.ContainsKey(empId))
                                {
                                    Master.AddDifference(
                                        $"{empId}|ALL|Master:Employee Not Found",
                                        "High",
                                        "Formula / Config / Lookup Error",
                                        empId,
                                        "ALL (CTC New)",
                                        "Current Master vs CTC New",
                                        "(Employee Not Found in Master Lookup)",
                                        "(New Joiner)",
                                        "Missing in Master",
                                        $"New joiner {empId} could not be matched in Current Master lookup during CTC validation. Verify HR ID formatting in Current Master.");
                                    continue;
                                }

                                for (int row = 2; row <= newLastRow; row++)
                                {
                                    string masterColumn = newSheet.Cells[row, 1].Text.Trim();
                                    string formula = NormaliseFormula(newSheet.Cells[row, 2].Text.Trim());

                                    if (string.IsNullOrEmpty(masterColumn) ||
                                        string.IsNullOrEmpty(formula) ||
                                        Program.ShrinkString(masterColumn) == "")
                                        continue;

                                    ValidateCTCRow(empId, masterColumn, formula, paymentData, locations);
                                }
                            }
                        }
                        #endregion

                        #region Revision from 1st
                        bool sheetExists = fromFirstSheetConfig != null && fromFirstSheetConfig.Dimension != null;
                        //---------------------------------------
                        // CHECK "CTC From 1st" SHEET EXISTS
                        // — exit early if missing
                        //---------------------------------------
                        if (sheetExists)
                        {
                            var fromFirstSheet = p.Workbook.Worksheets["CTC From 1st"];

                            int fromFirstLastRow = fromFirstSheet.Dimension.End.Row;

                            var (extractedYear, extractedMonth) = Program.ExtractYearMonthFromFileName(filePath);
                            DateTime firstOfMonth = new DateTime(extractedYear, extractedMonth, 1);

                            var revisionEmployees = new HashSet<string>();
                            var existingPaymentData = new Dictionary<string, Dictionary<string, (double amt, double freqAmt)>>();

                            // Reset hridCol to inputSheet (was possibly overwritten for joinerSheet earlier)
                            hridCol = Program.getColumnNumber(filePath, inputSheet.Name, "HR ID");

                            for (int row = 2; row <= inputLastRow; row++)
                            {
                                string hrid = inputSheet.Cells[row, hridCol].Text.Trim().Replace(".0", "");
                                string code = inputSheet.Cells[row, codeCol].Text;
                                double amt = inputSheet.Cells[row, amountCol].GetValue<double>();
                                double freqAmt = inputSheet.Cells[row, freqAmtCol].GetValue<double>();

                                if (string.IsNullOrEmpty(hrid)) continue;
                                if (Master.newjoiners.Contains(hrid)) continue; // already handled above

                                string startDateText = inputSheet.Cells[row, startDateCol].Text.Trim();
                                if (!DateTime.TryParseExact(startDateText,
                                        "yyyy-MM-dd", CultureInfo.InvariantCulture,
                                        DateTimeStyles.None, out DateTime startDate))
                                    continue;

                                if (startDate.Date != firstOfMonth.Date) continue;

                                revisionEmployees.Add(hrid);

                                if (!existingPaymentData.ContainsKey(hrid))
                                    existingPaymentData[hrid] = new Dictionary<string, (double, double)>();

                                // For revision employees we keep the latest value (no accumulation)
                                existingPaymentData[hrid][code] = (amt, freqAmt);
                            }

                            //---------------------------------------
                            // LOOP REVISION EMPLOYEES → CTC From 1st sheet
                            //---------------------------------------
                            foreach (var empId in revisionEmployees)
                            {
                                if (!Program.CurrentEmployeeMaster.ContainsKey(empId))
                                {
                                    Master.AddDifference(
                                        $"{empId}|ALL|Master:Employee Not Found",
                                        "High",
                                        "Formula / Config / Lookup Error",
                                        empId,
                                        "ALL (CTC From 1st)",
                                        "Current Master vs Payments and Deductions",
                                        "(Employee Not Found in Master)",
                                        "(Revision on 1st of Month)",
                                        "Missing in Master",
                                        $"Employee {empId} has a salary entry effective on the 1st of the month in 'Payments and Deductions' but was not found in Current Master. Confirm if employee is active in Master.");
                                    continue;
                                }

                                for (int row = 2; row <= fromFirstLastRow; row++)
                                {
                                    string masterColumn = fromFirstSheet.Cells[row, 1].Text.Trim();
                                    string formula = NormaliseFormula(fromFirstSheet.Cells[row, 2].Text.Trim());

                                    if (string.IsNullOrEmpty(masterColumn) ||
                                        string.IsNullOrEmpty(formula) ||
                                        Program.ShrinkString(masterColumn) == "")
                                        continue;

                                    ValidateCTCRow(empId, masterColumn, formula, existingPaymentData, locations);
                                }
                            }
                        }
                        else 
                        {
                            Program.Log("CTC From 1st comparison skipped: config sheet is missing or empty.");
                        }
                        #endregion
                    }
                }

                Console.WriteLine("New Joiner CTC comparison completed.");
            }
            catch (Exception ex)
            {
                Program.Log("CTC Compare Error : " + ex);
            }
        }

        public static string ExtractCode(string formula)
        {
            int start = formula.IndexOf("(") + 1;
            int end = formula.IndexOf(")");
            return formula.Substring(start, end - start).Trim();
        }
    }
}
