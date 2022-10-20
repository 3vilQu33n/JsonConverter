using System;
using System.Collections.Generic;
using Excel = Microsoft.Office.Interop.Excel;
using Newtonsoft.Json;

namespace JsonConverter
{
    public class Adapters
    {
        [JsonIgnore] public bool IsFilled => !string.IsNullOrEmpty(Name);
        [JsonIgnore] string WorksheetName { get; set; }

        public string Name { get; set; }
        public string Configuration { get; set; }
        public void SetConfiguration(string configuration)
        {
            try
            {
                Configuration = configuration;
            }
            catch (Exception e)
            {
                Configuration = null;
            }
        }
        public bool Enabled { get; set; }
        public  void SetEnabled(string enabled)
        {
            try
            {
                bool convertedValue = Convert.ToBoolean(enabled);
                Enabled = convertedValue;
            }
            catch (Exception e)
            {
                Enabled = false;
            }
        }
        public string AdapterType { get; set; }
        public string TimeZone { get; set; }
        public string TraceLevel { get; set; }
        public string ServerName { get; set; }
        public List<UserAssignments> UserAssignments;
        public string OwnerName { get; set; }

        public Adapters()
        {
            UserAssignments = new List<UserAssignments>();
        }

        public static List<Adapters> GetAdaptersList(Excel.Workbook dasWorkbook)
        {
            Excel.Worksheet localWorksheet = dasWorkbook.Worksheets[ExcelVariables.Adapters.worksheetName] as Excel.Worksheet;
            List<Adapters> adaptersList = new List<Adapters>();
            if (localWorksheet != null)
            {
                localWorksheet.Activate();
                int rowCount = ExcelFunctions.LastRowTotal(localWorksheet);
                int colCount = ExcelFunctions.LastColumnTotal(localWorksheet);

                for (int row = 1; row <= rowCount; row++)
                {
                    if (row > 1)
                    {
                        Adapters adapters = new Adapters();

                        for (int column = 1; column <= colCount; column++)
                        {
                            if (((Excel.Range)localWorksheet.Cells[row,column]).Value == null)
                            {
                                continue;
                            }
                            else
                            {
                                try
                                {
                                    string header = ((Excel.Range)localWorksheet.Cells[1, column]).Value.ToString();

                                    if (header == ExcelVariables.Adapters.configuration)
                                    {
                                        adapters.SetConfiguration(((Excel.Range)localWorksheet.Cells[row, column]).Value.ToString());
                                    }
                                    else if (header == ExcelVariables.Adapters.enabled)
                                    {
                                        adapters.SetEnabled(((Excel.Range)localWorksheet.Cells[row, column]).Value.ToString());
                                    }
                                    else if (header == ExcelVariables.Adapters.name)
                                    {
                                        adapters.Name =
                                            ((Excel.Range)localWorksheet.Cells[row, column]).Value.ToString();
                                    }
                                    else if (header == ExcelVariables.Adapters.adapterType)
                                    {
                                        adapters.AdapterType = ((Excel.Range)localWorksheet.Cells[row, column]).Value
                                            .ToString();
                                    }
                                    else if (header == ExcelVariables.Adapters.ownerName)
                                    {
                                        adapters.OwnerName = ((Excel.Range)localWorksheet.Cells[row, column]).Value
                                            .ToString();
                                    }
                                    else if (header == ExcelVariables.Adapters.serverName)
                                    {
                                        adapters.ServerName = ((Excel.Range)localWorksheet.Cells[row, column]).Value
                                            .ToString();
                                    }
                                    else if (header == ExcelVariables.Adapters.timeZone)
                                    {
                                        adapters.TimeZone = ((Excel.Range)localWorksheet.Cells[row, column]).Value
                                            .ToString();
                                    }
                                    else if (header == ExcelVariables.Adapters.traceLevel)
                                    {
                                        adapters.TraceLevel = ((Excel.Range)localWorksheet.Cells[row, column]).Value
                                            .ToString();
                                    }
                                    
                                    
                                }
                                catch (Exception e)
                                {
                                    Console.WriteLine(e);
                                    throw;
                                }
                            }
                        }

                        if (adapters.IsFilled)
                        {
                            adaptersList.Add(adapters);
                        }
                    }
                }
            }

            return adaptersList;
        }

        public static void AssignUserAssignmentsToAdapters(List<Adapters> adaptersList,
            List<UserAssignments> userAssignmentsList)
        {
            Adapters currentAdapter = null;
            for (int i = 0; i < adaptersList.Count; i++)
            {
                currentAdapter = adaptersList[i];
                for (int j = 0; j < userAssignmentsList.Count; j++)
                {
                    if (userAssignmentsList[j].EntityType == "Adapter")
                    {
                        currentAdapter.UserAssignments.Add(JsonConverter.UserAssignments.CopyUserAssignment(userAssignmentsList[j]));
                    }
                }

                if (currentAdapter.UserAssignments.Count == 0)
                {
                    currentAdapter.UserAssignments = null;
                }
            }
        }

    }
}