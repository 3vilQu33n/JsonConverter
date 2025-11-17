using System;
using System.Collections.Generic;
using Newtonsoft.Json;
using Excel = Microsoft.Office.Interop.Excel;

namespace JsonConverter
{
    public class ScriptSignals
    {
        [JsonIgnore] public bool IsFilled => !string.IsNullOrEmpty(DeviceName);
        private string DeviceName { get; set; }
        private string SignalName { get; set; }
        private string ParameterName { get; set; }
        private double TestValue { get; set; }

        private void SetTestValue(string testValue)
        {
            try
            {
                double convertedValue = Convert.ToDouble(testValue);
                TestValue = convertedValue;

            }
            catch (Exception e)
            {
                TestValue = 0;
            }
        }

        public static List<ScriptSignals> GetScriptSignalsList(Excel.Workbook dasWorkbook)
        {
            Excel.Worksheet localWorksheet = (dasWorkbook.Worksheets[ExcelVariables.ScriptSignals.worksheetName] as Excel.Worksheet);
            List<ScriptSignals> scriptSignalsList = new List<ScriptSignals>();
            if (localWorksheet != null)
            {
                localWorksheet.Activate();
                int rowCount = ExcelFunctions.LastRowTotal(localWorksheet);
                int colCount = ExcelFunctions.LastColumnTotal(localWorksheet);

                for (int row = 1; row <= rowCount; row++)
                {
                    if (row > 1)
                    {
                        ScriptSignals scriptSignals = new ScriptSignals();
                        for (int column = 1; column <= colCount; column++)
                        {
                            if (((Excel.Range)localWorksheet.Cells[row, column]).Value == null)
                            {
                                continue;
                            }
                            else
                            {
                                try
                                {
                                    string header = ((Excel.Range)localWorksheet.Cells[1, column]).Value.ToString();

                                    if (header == ExcelVariables.ScriptSignals.deviceName)
                                    {
                                        scriptSignals.DeviceName = ((Excel.Range)localWorksheet.Cells[row, column]).Value.ToString();
                                    }
                                    else if (header == ExcelVariables.ScriptSignals.parameterName)
                                    {
                                        scriptSignals.ParameterName = ((Excel.Range)localWorksheet.Cells[row, column]).Value.ToString();
                                    }
                                    else if (header == ExcelVariables.ScriptSignals.signalName)
                                    {
                                        scriptSignals.SignalName = ((Excel.Range)localWorksheet.Cells[row, column]).Value.ToString();
                                    }
                                    else if (header == ExcelVariables.ScriptSignals.testValue)
                                    {
                                        scriptSignals.SetTestValue(((Excel.Range)localWorksheet.Cells[row, column]).Value.ToString());
                                    }
                                }
                                catch (Exception e)
                                {
                                    Console.WriteLine(e);
                                    throw;
                                }
                            }
                        }

                        if (scriptSignals.IsFilled)
                        {
                            scriptSignalsList.Add(scriptSignals);
                        }
                    }
                }
            }


            return scriptSignalsList;
        }

        public static ScriptSignals CopyScriptSignals(ScriptSignals original)
        {
            ScriptSignals copy = new ScriptSignals();
            copy.DeviceName = original.DeviceName;
            copy.ParameterName = original.ParameterName;
            copy.SignalName = original.SignalName;
            copy.TestValue = original.TestValue;
            return copy;
        }
    }
}