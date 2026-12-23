using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using NCalc;
using OfficeOpenXml;

namespace QC_Automation
{
    public class Variable
    {
        public static void CompareVariableWithGTN(string filePath)
        {
            try
            {
                if (string.IsNullOrWhiteSpace(filePath) || !File.Exists(filePath))
                {
                    Program.Log("Variable comparison skipped: payroll input file path is empty or the file does not exist.");
                    return;
                }

                using (var package = new ExcelPackage(new FileInfo(filePath)))
                {
                    var sheet = package.Workbook.Worksheets["Variable Pay Inputs Data"];
                    if (sheet == null || sheet.Dimension == null)
                    {
                        Program.Log("Variable comparison skipped: input sheet 'Variable Pay Inputs Data' is missing or empty in " + Path.GetFileName(filePath) + ".");
                        return;
                    }

                    int lastRow = sheet.Dimension.End.Row;

                    int hridCol = Program.getColumnNumber(filePath, sheet.Name, "HR ID");
                    int elementCol = Program.getColumnNumber(filePath, sheet.Name, "Pay Element Short Code");
                    int amountCol = Program.getColumnNumber(filePath, sheet.Name, "Amount");
                    if (hridCol < 1 || elementCol < 1 || amountCol < 1)
                    {
                        Program.Log("Variable comparison skipped: required column 'HR ID', 'Pay Element Short Code', or 'Amount' is missing from 'Variable Pay Inputs Data'.");
                        return;
                    }

                    Dictionary<string, Dictionary<string, double>> variableData =
                        new Dictionary<string, Dictionary<string, double>>();

                    //---------------------------------------
                    // BUILD VARIABLE DATA
                    //---------------------------------------
                    
                    for (int row = 2; row <= lastRow; row++)
                    {
                        string hrid = sheet.Cells[row, hridCol].Text.Trim().Replace(".0", "");
                        string element = sheet.Cells[row, elementCol].Text.Trim();
                        double amount = sheet.Cells[row, amountCol].GetValue<double>();

                        if (string.IsNullOrEmpty(hrid))
                            continue;

                        if (!variableData.ContainsKey(hrid))
                            variableData[hrid] = new Dictionary<string, double>();

                        if (!variableData[hrid].ContainsKey(element))
                            variableData[hrid][element] = 0;

                        variableData[hrid][element] += amount;
                    }
                    //---------------------------------------
                    // UNITS CALCULATION
                    //---------------------------------------

                    // Same lookup as the Column Comparison step: client folder, ignoring Excel ~$ lock files.
                    string configFile = Program.FindClientConfigFile();

                    if (configFile != null)
                    {
                        using (var unitsPackage = new ExcelPackage(new FileInfo(configFile)))
                        {
                            var unitSheet = unitsPackage.Workbook.Worksheets["Variable Units Calculation"];
                            if (unitSheet == null || unitSheet.Dimension == null)
                                Program.Log("Variable unit calculation skipped: config file '" + Path.GetFileName(configFile) + "' has no populated 'Variable Units Calculation' sheet. Continuing with input amounts.");
                            else
                            {
                                int unitLastRow = unitSheet.Dimension.End.Row;
                                Dictionary<string, string> unitFormulas = new Dictionary<string, string>();

                                for (int r = 2; r <= unitLastRow; r++)
                                {
                                    string col = unitSheet.Cells[r, 1].Text.Trim();
                                    string formula = unitSheet.Cells[r, 2].Text.Trim();
                                    if (!string.IsNullOrEmpty(col))
                                        unitFormulas[Program.ShrinkString(col)] = formula;
                                }

                                foreach (var emp in variableData.Keys.ToList())
                                {
                                    foreach (var element in variableData[emp].Keys.ToList())
                                    {
                                        string key = Program.ShrinkString(element);
                                        if (!unitFormulas.ContainsKey(key)) continue;

                                        string formula = unitFormulas[key]
                                            .Replace("+", " +  ").Replace("-", " - ")
                                            .Replace("*", " * ").Replace("/", " / ")
                                            .Replace("amt(", "amount(");
                                        try
                                        {
                                            string converted = Master.ReplaceAmountPlaceholders(formula, emp);
                                            Expression ex = new Expression(converted);
                                            ex.Parameters["value"] = variableData[emp][element];
                                            ex.Parameters["units"] = variableData[emp][element];
                                            ex.Parameters["unit"] = variableData[emp][element];
                                            ex.Parameters["previousmonthtotaldays"] = Program.previousmonthdays;
                                            ex.Parameters["currentmonthtotaldays"] = Program.currentmonthdays;
                                            variableData[emp][element] = Convert.ToDouble(ex.Evaluate());
                                        }
                                        catch
                                        {
                                            Program.Log($"Units calculation failed : {emp} {element}");
                                        }
                                    }
                                }
                            }
                        }
                    }
                    else
                    {
                        Program.Log("Variable unit calculation skipped: no client config workbook was found. Continuing with input amounts.");
                    }
                    #region column conversion
                    //---------------------------------------
                    // COLUMN CONVERSION (RENAME VARIABLE DATA KEYS)
                    //---------------------------------------

                    Dictionary<string, string> columnMapping = new Dictionary<string, string>();

                    if (configFile != null)
                    {
                        Program.configFile = configFile;
                        using (var configPackage = new ExcelPackage(new FileInfo(configFile)))
                        {
                            var mapSheet = configPackage.Workbook.Worksheets["Column Conversion"];

                            if (mapSheet != null && mapSheet.Dimension != null)
                            {
                                int mapLastRow = mapSheet.Dimension.End.Row;

                                for (int r = 2; r <= mapLastRow; r++)
                                {
                                    string inputCol = mapSheet.Cells[r, 1].Text.Trim();
                                    string gtnCol = mapSheet.Cells[r, 2].Text.Trim();

                                    if (!string.IsNullOrEmpty(inputCol) && !string.IsNullOrEmpty(gtnCol))
                                    {
                                        columnMapping[Program.ShrinkString(inputCol)] = gtnCol;
                                    }
                                }
                            }
                        }
                    }
                    else
                        Program.Log("Column conversion skipped: no client config workbook was found. Comparing using input element names.");

                    //---------------------------------------
                    // APPLY RENAMING
                    //---------------------------------------

                    foreach (var emp in variableData.Keys.ToList())
                    {
                        var newDict = new Dictionary<string, double>();

                        foreach (var element in variableData[emp])
                        {
                            string originalKey = element.Key;
                            string normalizedKey = Program.ShrinkString(originalKey);

                            string finalKey = originalKey;

                            if (columnMapping.ContainsKey(normalizedKey))
                            {
                                finalKey = columnMapping[normalizedKey];

                                Program.Log($"Column renamed: {originalKey} → {finalKey}");
                            }

                            // HANDLE DUPLICATES AFTER RENAMING
                            if (!newDict.ContainsKey(finalKey))
                                newDict[finalKey] = 0;

                            newDict[finalKey] += element.Value;
                        }

                        variableData[emp] = newDict;
                    }
                    #endregion
                    //---------------------------------------
                    // COMPARE WITH GTN
                    //---------------------------------------
                    HashSet<string> TotalVariableElements = new HashSet<string>();
                    foreach (var emp in variableData)
                    {
                        string empId = emp.Key;

                        // EMPLOYEE NOT FOUND
                        if (!Master.CurrentGTNData.ContainsKey(empId))
                        {
                            foreach (var element in emp.Value)
                            {
                                string legacy = $"{empId}|{element.Key}|GTN:Employee Not Found|Input:{element.Value}";
                                Master.AddDifference(
                                    legacy,
                                    "High",
                                    "Variable Pay vs GTN",
                                    empId,
                                    element.Key,
                                    "Variable Pay Inputs Data -> GTN",
                                    "(Employee Not in GTN)",
                                    element.Value.ToString("N2"),
                                    "Missing in GTN",
                                    $"Employee has Variable Pay input ({element.Value:N2}) for '{element.Key}' in 'Variable Pay Inputs Data', but was not found in GTN. Check if employee was excluded, separated, or missed in the payroll run.");
                            }

                            continue;
                        }
                        
                        foreach (var element in emp.Value)
                        {
                            string payElement = element.Key;
                            TotalVariableElements.Add(payElement);
                            double inputValue = element.Value;

                            string matchedColumn = null;

                            //---------------------------------------
                            // FIND COLUMN USING SHRINKSTRING
                            //---------------------------------------

                            foreach (var gtnColumn in Master.CurrentGTNData[empId].Keys)
                            {
                                if (Program.ShrinkString(gtnColumn) ==
                                    Program.ShrinkString(payElement))
                                {
                                    matchedColumn = gtnColumn;
                                    break;
                                }
                            }

                            //---------------------------------------
                            // COLUMN NOT FOUND
                            //---------------------------------------

                            if (matchedColumn == null)
                            {
                                string legacy = $"{empId}|{payElement}|Master:Column Not Found|Input:{inputValue}";
                                Master.AddDifference(
                                    legacy,
                                    "High",
                                    "Variable Pay vs GTN",
                                    empId,
                                    payElement,
                                    "Variable Pay Inputs Data -> GTN",
                                    "(Column Not Found in GTN)",
                                    inputValue.ToString("N2"),
                                    "Column Not Mapped",
                                    $"Pay element '{payElement}' has Variable Pay input ({inputValue:N2}) but no matching column in GTN. Verify pay element mapping in Config ('Column Conversion') or check GTN register.");

                                continue;
                            }

                            //---------------------------------------
                            // VALUE COMPARISON
                            //---------------------------------------

                            double gtnValue = 0;

                            double.TryParse(
                                Master.CurrentGTNData[empId][matchedColumn],
                                out gtnValue
                            );

                            if (Math.Abs(Math.Abs(gtnValue) - Math.Abs(inputValue)) > 0.75)
                            {
                                string diff =
                                    $"{empId}|{payElement}|Master:{gtnValue}|Input:{inputValue}";
                                double delta = inputValue - gtnValue;
                                Master.AddDifference(
                                    diff,
                                    "High",
                                    "Variable Pay vs GTN",
                                    empId,
                                    payElement,
                                    "Variable Pay Inputs Data vs GTN",
                                    gtnValue.ToString("N2"),
                                    inputValue.ToString("N2"),
                                    delta.ToString("+0.##;-0.##;0"),
                                    $"Variable Pay input ({inputValue:N2}) differs from GTN ({gtnValue:N2}) by {delta:+0.##;-0.##;0}. Check unit calculation formula in Config, proration, or manual GTN override.");
                            }
                        }
                        
                    }
                    //---------------------------------------
                    // GTN → INPUT CROSS VERIFICATION (FILTERED BY ELEMENTS)
                    //---------------------------------------

                    foreach (var gtnEmp in Master.CurrentGTNData)
                    {
                        string empId = gtnEmp.Key;

                        bool empExistsInInput = variableData.ContainsKey(empId);

                        foreach (var gtnElement in gtnEmp.Value)
                        {
                            string gtnColumn = gtnElement.Key;

                            // ✅ Only check elements present in TotalVariableElements
                            bool isRelevant = TotalVariableElements.Any(e =>
                                Program.ShrinkString(e) == Program.ShrinkString(gtnColumn)
                            );

                            if (!isRelevant)
                                continue;

                            double gtnValue = 0;
                            double.TryParse(gtnElement.Value, out gtnValue);

                            // Ignore near-zero values
                            if (Math.Abs(gtnValue) <= 0.75)
                                continue;

                            //---------------------------------------
                            // CASE 1: Employee NOT in input
                            //---------------------------------------

                            if (!empExistsInInput)
                            {
                                string legacy = $"{empId}|{gtnColumn}|{gtnValue}|Input:Employee Missing in variable";
                                Master.AddDifference(
                                    legacy,
                                    "High",
                                    "Variable Pay vs GTN",
                                    empId,
                                    gtnColumn,
                                    "GTN -> Variable Pay Inputs Data",
                                    gtnValue.ToString("N2"),
                                    "(Employee Missing in Variable Input)",
                                    "Missing in Input",
                                    $"GTN shows {gtnValue:N2} for '{gtnColumn}', but Employee {empId} has no entry in 'Variable Pay Inputs Data'. Confirm if this is a recurring/manual payout or an unintended GTN payment.");
                                continue;
                            }

                            //---------------------------------------
                            // CASE 2: Employee exists → check element
                            //---------------------------------------

                            var inputElements = variableData[empId];

                            bool elementExists = inputElements.Keys.Any(e =>
                                Program.ShrinkString(e) == Program.ShrinkString(gtnColumn)
                            );

                            if (!elementExists)
                            {
                                string legacy = $"{empId}|{gtnColumn}|{gtnValue}|Input:Value missing in variable";
                                Master.AddDifference(
                                    legacy,
                                    "High",
                                    "Variable Pay vs GTN",
                                    empId,
                                    gtnColumn,
                                    "GTN -> Variable Pay Inputs Data",
                                    gtnValue.ToString("N2"),
                                    "(Element Missing in Variable Input)",
                                    "Missing in Input",
                                    $"GTN shows {gtnValue:N2} for '{gtnColumn}', but this pay element is missing for Employee {empId} in 'Variable Pay Inputs Data'. Confirm source/authorization of the GTN payout.");
                            }
                        }
                    }
                    Console.WriteLine("Variable vs GTN comparison completed.");
                }
            }
            catch (Exception ex)
            {
                Program.Log("Variable Error : " + ex);
            }
        }
    }
}
