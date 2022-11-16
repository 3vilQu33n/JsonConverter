using System;
using System.Reflection.Emit;
using Excel = Microsoft.Office.Interop.Excel;
using Newtonsoft.Json;


namespace JsonConverter
{
    public class CompressionSettings
    {
        
        public int Deviation { get; set; }

        public void SetDeviation(string deviation)
        {
            try
            {
                int convertedValue = Convert.ToInt32(deviation);
                Deviation = convertedValue;
            }
            catch (Exception e)
            {
                Deviation = 0;
            }
        }
        public int MinimumTimeInterval { get; set; }

        public void SetMinimumTimeInterval(string minimumTimeInterval)
        {
            try
            {
                int convertedValue = Convert.ToInt32(minimumTimeInterval);
                MinimumTimeInterval = convertedValue;
            }
            catch (Exception e)
            {
                MinimumTimeInterval = 0;
            }
        }
        public int MaximumTimeInterval { get; set; }

        public void SetMaximumTimeInterval(string maximumTimeInterval)
        {
            try
            {
                int convertedValue = Convert.ToInt32(maximumTimeInterval);
                MaximumTimeInterval = convertedValue;
            }
            catch (Exception e)
            {
                MaximumTimeInterval = 0;
            }
        }

        public static CompressionSettings GetCompressionSettings(Excel.Workbook dasWorkbook)
        {
            Excel.Worksheet localWorksheet = (dasWorkbook.Worksheets[ExcelVariables.CompressionSettings.worksheetName] as Excel.Worksheet);
            CompressionSettings compressionSettings = new CompressionSettings();
            if (localWorksheet != null)
            {
                int rowCount = ExcelFunctions.LastRowTotal(localWorksheet);
                int colCount = ExcelFunctions.LastColumnTotal(localWorksheet);

                for (int row = 1; row <= rowCount; row++)
                {
                    if (row > 1)
                    {
                        CompressionSettings CompressionSettings = new CompressionSettings();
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

                                    if (header == ExcelVariables.CompressionSettings.deviation)
                                    {
                                        compressionSettings.SetDeviation(((Excel.Range)localWorksheet.Cells[row, column]).Value.ToString());
                                    }
                                    else if (header == ExcelVariables.CompressionSettings.maximumTimeInterval)
                                    {
                                        compressionSettings.SetMaximumTimeInterval(((Excel.Range)localWorksheet.Cells[row, column]).Value.ToString());
                                    }
                                    else if (header == ExcelVariables.CompressionSettings.minimumTimeInterval)
                                    {
                                        compressionSettings.SetMinimumTimeInterval(((Excel.Range)localWorksheet.Cells[row, column]).Value.ToString());
                                    }
                                }
                                catch (Exception e)
                                {
                                    Console.WriteLine(e);
                                    throw;
                                }
                            }
                        }

                        
                    }
                }
            }

            return compressionSettings;
        }

    }
}