using System;
using System.Collections.Generic;
using Newtonsoft.Json;
using Excel = Microsoft.Office.Interop.Excel;

namespace JsonConverter
{
    public class MeasureAggregations
    {
        [JsonIgnore] private bool IsFilled => !string.IsNullOrEmpty(EntityName);
        [JsonIgnore] public  string EntityName { get; set; }
        [JsonIgnore] public  string EntityType { get; set; }

        private  string MeasureGroup { get; set; }
        private  string MeasureType { get; set; }

        public static List<MeasureAggregations> GetMeasureAggregationsList(Excel.Workbook dasWorkbook)
        {
            Excel.Worksheet localWorksheet =
                (dasWorkbook.Worksheets[ExcelVariables.MeasureAggregations.worksheetName] as Excel.Worksheet);
            List<MeasureAggregations> measureAggregationsList = new List<MeasureAggregations>();
            if (localWorksheet != null)
            {
                localWorksheet.Activate();
                int rowCount = ExcelFunctions.LastRowTotal(localWorksheet);
                int colCount = ExcelFunctions.LastColumnTotal(localWorksheet);

                for (int row = 1; row <= rowCount; row++)
                {
                    if (row > 1)
                    {
                        MeasureAggregations measureAggregations = new MeasureAggregations();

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

                                    if (header == ExcelVariables.MeasureAggregations.entityName)
                                    {
                                        measureAggregations.EntityName = ((Excel.Range)localWorksheet.Cells[row, column]).Value.ToString();
                                    }
                                    else if (header == ExcelVariables.MeasureAggregations.entityType)
                                    {
                                        measureAggregations.EntityType = ((Excel.Range)localWorksheet.Cells[row, column]).Value.ToString();
                                    }
                                    else if (header == ExcelVariables.MeasureAggregations.measureGroup)
                                    {
                                        measureAggregations.MeasureGroup = ((Excel.Range)localWorksheet.Cells[row, column]).Value.ToString();
                                    }
                                    else if (header == ExcelVariables.MeasureAggregations.measureType)
                                    {
                                        measureAggregations.MeasureType = ((Excel.Range)localWorksheet.Cells[row, column]).Value.ToString();
                                    }
                                }
                                catch (Exception e)
                                {
                                    Console.WriteLine(e);
                                    throw;
                                }
                            }
                        }

                        if (measureAggregations.IsFilled)
                        {
                            measureAggregationsList.Add(measureAggregations);
                        }
                    }
                }
            }

            return measureAggregationsList;
        }
        
        public static MeasureAggregations CopyMeasureAggregation(MeasureAggregations original)
        {
            MeasureAggregations copy = new MeasureAggregations();
            copy.EntityName = original.EntityName;
            copy.EntityType = original.EntityType;
            copy.MeasureGroup = original.MeasureGroup;
            copy.MeasureType = original.MeasureType;
            return copy;
        }

    }

}