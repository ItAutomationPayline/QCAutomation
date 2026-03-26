using System;
using System.Collections.Generic;
using System.IO;
using NCalc;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using OfficeOpenXml;
using static OfficeOpenXml.ExcelErrorValue;
using System.Text.RegularExpressions;

namespace QC_Automation
{
    public class NewCTC
    {
        public static void CompareNewCTCWithMaster(string filePath)
        {
            try
            {
                //---------------------------------------
                // CHECK SHEET EXISTS
                //---------------------------------------
                using (var p = new ExcelPackage(new FileInfo(Program.configFile)))
                {
                    var sheet = p.Workbook.Worksheets["CTC New"];
                    if (sheet == null) return;

                    int lastRow = sheet.Dimension.End.Row;

                    //---------------------------------------
                    // LOAD PAYMENTS & DEDUCTIONS
                    //---------------------------------------
                    using (var package = new ExcelPackage(new FileInfo(filePath)))
                    {
                        var inputSheet = package.Workbook.Worksheets["Payments and Deductions"];

                        int inputLastRow = inputSheet.Dimension.End.Row;

                        int hridCol = Master.getColumnNumber(filePath, inputSheet.Name, "HR ID");
                        int codeCol = Master.getColumnNumber(filePath, inputSheet.Name, "Pay Element Short Code");
                        int amountCol = Master.getColumnNumber(filePath, inputSheet.Name, "Amount");
                        int freqAmountCol = Master.getColumnNumber(filePath, inputSheet.Name, "Frequency Amount");

                        //---------------------------------------
                        // BUILD PAYMENT DATA
                        //---------------------------------------
                        Dictionary<string, Dictionary<string, (double amt, double freqAmt)>> paymentData
                            = new Dictionary<string, Dictionary<string, (double, double)>>();

                        for (int row = 2; row <= inputLastRow; row++)
                        {
                            string hrid = inputSheet.Cells[row, hridCol].Text.Trim().Replace(".0", "");
                            string code = inputSheet.Cells[row, codeCol].Text.Trim();

                            double amt = inputSheet.Cells[row, amountCol].GetValue<double>();
                            double freqAmt = inputSheet.Cells[row, freqAmountCol].GetValue<double>();

                            if (string.IsNullOrEmpty(hrid)) continue;

                            if (!paymentData.ContainsKey(hrid))
                                paymentData[hrid] = new Dictionary<string, (double, double)>();

                            if (!paymentData[hrid].ContainsKey(code))
                                paymentData[hrid][code] = (0, 0);

                            var existing = paymentData[hrid][code];
                            paymentData[hrid][code] = (existing.amt + amt, existing.freqAmt + freqAmt);
                        }

                        //---------------------------------------
                        // LOOP NEW JOINERS
                        //---------------------------------------
                        foreach (var empId in Master.newjoiners)
                        {
                            //---------------------------------------
                            // EMPLOYEE NOT FOUND IN MASTER
                            //---------------------------------------
                            if (!Program.CurrentEmployeeMaster.ContainsKey(empId))
                            {
                                Master.Differences.Add($"{empId}|ALL|Master:Employee Not Found");
                                continue;
                            }

                            var gtnData = Program.CurrentEmployeeMaster[empId];

                            //---------------------------------------
                            // LOOP CTC NEW ROWS
                            //---------------------------------------
                            for (int row = 2; row <= lastRow; row++)
                            {
                                string masterColumn = sheet.Cells[row, 1].Text.Trim();
                                string formula = sheet.Cells[row, 2].Text.Trim();
                                formula = formula.Replace("+"," + ");
                                formula = formula.Replace("-"," - ");
                                formula = formula.Replace("*"," * ");
                                formula = formula.Replace("/"," / ");
                                if (string.IsNullOrEmpty(masterColumn) || string.IsNullOrEmpty(formula))
                                    continue;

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

                                        ex.Parameters["previousmonthtotaldays"] = Master.GetPreviousMonthTotalDays();
                                        ex.Parameters["currentmonthtotaldays"] = Master.GetCurrentMonthTotalDays();

                                        calculatedValue = Convert.ToDouble(ex.Evaluate());

                                        if (Math.Abs(Math.Abs(Convert.ToDouble(Program.CurrentEmployeeMaster[empId][masterColumn])) - Math.Abs(calculatedValue)) > 0)
                                        {
                                            string diff = $"{empId} | {masterColumn} | Master:{Convert.ToDouble(Program.CurrentEmployeeMaster[empId][masterColumn])} | Input:{calculatedValue}";
                                            Master.Differences.Add(diff);
                                        }
                                    }
                                    catch
                                    {
                                        Master.Differences.Add($"{empId}|{masterColumn}|amt() evaluation failed");
                                        continue;
                                    }
                                }

                                //---------------------------------------
                                // CASE 2: fixedamount(code)
                                //---------------------------------------
                                else if (formula.ToLower().Contains("fixedamount"))
                                {
                                    string code = ExtractCode(formula);

                                    if (!paymentData.ContainsKey(empId))
                                    {
                                        Master.Differences.Add($"{empId}|{code}|Input:Employee Missing in Payments");
                                        continue;
                                    }

                                    var match = paymentData[empId].Keys.FirstOrDefault(x =>
                                        Master.ShrinkString(x) == Master.ShrinkString(code));

                                    if (match == null)
                                    {
                                        Master.Differences.Add($"{empId}|{code}|Input:PayElement Not Found");
                                        continue;
                                    }

                                    calculatedValue = paymentData[empId][match].amt;
                                    if (Math.Abs(Math.Abs(Convert.ToDouble(Program.CurrentEmployeeMaster[empId][masterColumn])) - Math.Abs(calculatedValue)) > 0)
                                    {
                                        string diff = $"{empId} | {masterColumn} | Master:{Convert.ToDouble(Program.CurrentEmployeeMaster[empId][masterColumn])} | Input:{calculatedValue}";
                                        Master.Differences.Add(diff);
                                    }
                                }

                                //---------------------------------------
                                // CASE 3: fixedfrequencyamount(code)
                                //---------------------------------------
                                else if (formula.ToLower().Contains("fixedfrequencyamount"))
                                {
                                    string code = ExtractCode(formula);

                                    if (!paymentData.ContainsKey(empId))
                                    {
                                        Master.Differences.Add($"{empId}|Input:Employee Missing in Payments");
                                        continue;
                                    }

                                    var match = paymentData[empId].Keys.FirstOrDefault(x =>
                                        Master.ShrinkString(x) == Master.ShrinkString(code));

                                    if (match == null)
                                    {
                                        Master.Differences.Add($"{empId}|{code}|Input:PayElement Not Found");
                                        continue;
                                    }

                                    calculatedValue = paymentData[empId][match].freqAmt;
                                    if (Math.Abs(Math.Abs(Convert.ToDouble(Program.CurrentEmployeeMaster[empId][masterColumn])) - Math.Abs(calculatedValue)) > 0)
                                    {
                                        string diff = $"{empId} | {masterColumn} | Master:{Convert.ToDouble(Program.CurrentEmployeeMaster[empId][masterColumn])} | Input:{calculatedValue}";
                                        Master.Differences.Add(diff);
                                    }

                                }
                                else if (formula.All(char.IsDigit))
                                {
                                    if (!paymentData.ContainsKey(empId))
                                    {
                                        Master.Differences.Add($"{empId}|Input:Employee Missing in Payments");
                                        continue;
                                    }
                                    calculatedValue = Convert.ToDouble(formula);
                                    if (Math.Abs(Math.Abs(Convert.ToDouble(Program.CurrentEmployeeMaster[empId][masterColumn])) - Math.Abs(calculatedValue)) > 0)
                                    {
                                        string diff = $"{empId} | {masterColumn} | Master:{Convert.ToDouble(Program.CurrentEmployeeMaster[empId][masterColumn])} | Input:{calculatedValue}";
                                        Master.Differences.Add(diff);
                                    }
                                }
                            }
                        }
                    }
                }

                Console.WriteLine("New Joiner CTC comparison completed.");
            }
            catch (Exception ex)
            {
                Master.Log("CTC Compare Error : " + ex.Message);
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
