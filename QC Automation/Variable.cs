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
                using (var package = new ExcelPackage(new FileInfo(filePath)))
                {
                    var sheet = package.Workbook.Worksheets["Variable Pay Inputs Data"];

                    int lastRow = sheet.Dimension.End.Row;

                    int hridCol = Master.getColumnNumber(filePath, sheet.Name, "HR ID");
                    int elementCol = Master.getColumnNumber(filePath, sheet.Name, "Pay Element Short Code");
                    int amountCol = Master.getColumnNumber(filePath, sheet.Name, "Amount");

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

                    string unitsFile =
                        Directory.GetFiles(
                            Path.Combine(Master.OutputClientFolder),
                            "*config*",
                            SearchOption.TopDirectoryOnly
                        ).FirstOrDefault();

                    if (unitsFile != null)
                    {
                        using (var unitsPackage = new ExcelPackage(new FileInfo(unitsFile)))
                        {
                            var unitSheet = unitsPackage.Workbook.Worksheets["Variable Units Calculation"];

                            int unitLastRow = unitSheet.Dimension.End.Row;

                            Dictionary<string, string> unitFormulas =
                                new Dictionary<string, string>();

                            for (int r = 2; r <= unitLastRow; r++)
                            {
                                string col = unitSheet.Cells[r, 1].Text.Trim();
                                string formula = unitSheet.Cells[r, 2].Text.Trim();

                                if (!string.IsNullOrEmpty(col))
                                {
                                    unitFormulas[
                                        Master.ShrinkString(col)
                                    ] = formula;
                                }
                            }

                            //---------------------------------------
                            // APPLY FORMULAS
                            //---------------------------------------

                            foreach (var emp in variableData.Keys.ToList())
                            {
                                foreach (var element in variableData[emp].Keys.ToList())
                                {
                                    string key = Master.ShrinkString(element);

                                    if (!unitFormulas.ContainsKey(key))
                                        continue;

                                    string formula = unitFormulas[key];

                                    try
                                    {
                                        formula = formula.Replace("amt(", "amount(");

                                        string converted =
                                            Master.ReplaceAmountPlaceholders(
                                                formula,
                                                emp
                                            );

                                        Expression ex = new Expression(converted);

                                        ex.Parameters["value"] =
                                            variableData[emp][element];

                                        ex.Parameters["previousmonthtotaldays"] =
                                            Master.GetPreviousMonthTotalDays();
                                        ex.Parameters["currentmonthtotaldays"] =
                                           Master.GetCurrentMonthTotalDays();

                                        double calculated =
                                            Convert.ToDouble(ex.Evaluate());

                                        variableData[emp][element] = calculated;
                                    }
                                    catch
                                    {
                                        Master.Log(
                                            $"Units calculation failed : {emp} {element}"
                                        );
                                    }
                                }
                            }
                        }
                    }
                    #region column conversion
                    //---------------------------------------
                    // COLUMN CONVERSION (RENAME VARIABLE DATA KEYS)
                    //---------------------------------------

                    Dictionary<string, string> columnMapping = new Dictionary<string, string>();

                    string configFile =
                        Directory.GetFiles(
                            Path.Combine(Master.OutputClientFolder),
                            "*config*",
                            SearchOption.TopDirectoryOnly
                        ).FirstOrDefault();

                    if (configFile != null)
                    {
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
                                        columnMapping[Master.ShrinkString(inputCol)] = gtnCol;
                                    }
                                }
                            }
                        }
                    }

                    //---------------------------------------
                    // APPLY RENAMING
                    //---------------------------------------

                    foreach (var emp in variableData.Keys.ToList())
                    {
                        var newDict = new Dictionary<string, double>();

                        foreach (var element in variableData[emp])
                        {
                            string originalKey = element.Key;
                            string normalizedKey = Master.ShrinkString(originalKey);

                            string finalKey = originalKey;

                            if (columnMapping.ContainsKey(normalizedKey))
                            {
                                finalKey = columnMapping[normalizedKey];

                                Master.Log($"Column renamed: {originalKey} → {finalKey}");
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

                    foreach (var emp in variableData)
                    {
                        string empId = emp.Key;

                        // EMPLOYEE NOT FOUND
                        if (!Master.CurrentGTNData.ContainsKey(empId))
                        {
                            foreach (var element in emp.Value)
                            {
                                Master.Differences.Add(
                                    $"{empId}|{element.Key}|GTN:Employee Not Found|Input:{element.Value}"
                                );
                            }

                            continue;
                        }

                        foreach (var element in emp.Value)
                        {
                            string payElement = element.Key;
                            double inputValue = element.Value;

                            string matchedColumn = null;

                            //---------------------------------------
                            // FIND COLUMN USING SHRINKSTRING
                            //---------------------------------------

                            foreach (var gtnColumn in Master.CurrentGTNData[empId].Keys)
                            {
                                if (Master.ShrinkString(gtnColumn) ==
                                    Master.ShrinkString(payElement))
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
                                Master.Differences.Add(
                                    $"{empId}|{payElement}|Master:Column Not Found|Input:{inputValue}"
                                );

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

                                Master.Differences.Add(diff);
                            }
                        }
                    }

                    Console.WriteLine("Variable vs GTN comparison completed.");
                }
            }
            catch (Exception ex)
            {
                Master.Log("Variable Error : " + ex.Message);
            }
        }
    }
}