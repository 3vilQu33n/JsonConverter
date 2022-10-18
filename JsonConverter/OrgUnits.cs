using System;
using System.Collections.Generic;
using Excel = Microsoft.Office.Interop.Excel;
using Newtonsoft.Json;

namespace JsonConverter
{
    public class OrgUnits
    {
        [JsonIgnore] public bool IsFilled => !string.IsNullOrEmpty(Alias);
        public List<UserAssignments> UserAssignments;
        public List<MeasureAggregations> MeasureAggregations;

        public  string Alias { get; set; }
        public  string[] Path { get; set; }

        public  void SetPath(string path)
        {
            Path = path.Split('/');
            for (int i = 0; i < Path.Length; i++)
            {
                Path[i] = Path[i].Trim();
            }
        }

        public  string Page { get; set; }

        public OrgUnits()
        {
            UserAssignments = new List<UserAssignments>();
            MeasureAggregations = new List<MeasureAggregations>();
        }

        public static List<OrgUnits> GetOrgUnitsList(Excel.Workbook dasWorkbook)
        {
            Excel.Worksheet localWorksheet =
                (dasWorkbook.Worksheets[ExcelVariables.OrgUnits.worksheetName] as Excel.Worksheet);
            List<OrgUnits> orgUnitsList = new List<OrgUnits>();
            if (localWorksheet != null)
            {
                localWorksheet.Activate();
                int rowCount = ExcelFunctions.LastRowTotal(localWorksheet);
                int colCount = ExcelFunctions.LastColumnTotal(localWorksheet);

                for (int row = 1; row <= rowCount; row++)
                {
                    if (row > 1)
                    {
                        OrgUnits orgUnits = new OrgUnits();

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

                                    if (header == ExcelVariables.OrgUnits.alias)
                                    {
                                        orgUnits.Alias = ((Excel.Range)localWorksheet.Cells[row, column]).Value.ToString();
                                    }
                                    else if (header == ExcelVariables.OrgUnits.page)
                                    {
                                        orgUnits.Page = ((Excel.Range)localWorksheet.Cells[row, column]).Value.ToString();
                                    }
                                    else if (header == ExcelVariables.OrgUnits.path)
                                    {
                                        orgUnits.SetPath(((Excel.Range)localWorksheet.Cells[row, column]).Value.ToString());
                                    }
                                }
                                catch (Exception e)
                                {
                                    Console.WriteLine(e);
                                    throw;
                                }
                            }
                        }

                        if (orgUnits.IsFilled)
                        {
                            orgUnitsList.Add(orgUnits);
                        }
                    }
                }
                
            }

            return orgUnitsList;
        }
        
        public static void AssignUserAssignmentsToOrgUnits(List<OrgUnits> orgUnitsList, List<UserAssignments> userAssignmentsList)
        {
            OrgUnits currentOrgUnit = null;
            for (int i = 0; i < orgUnitsList.Count; i++)
            {
                currentOrgUnit = orgUnitsList[i];
                for (int j = 0; j < userAssignmentsList.Count; j++)
                {
                    if (userAssignmentsList[j].EntityType == "OrgUnit")
                    {
                        currentOrgUnit.UserAssignments.Add(JsonConverter.UserAssignments.CopyUserAssignment(userAssignmentsList[j]));
                    }
                }
                if (currentOrgUnit.UserAssignments.Count==0)
                {
                    currentOrgUnit.UserAssignments = null;
                }
            }
        }

        public static void AssignMeasureAggregationsToOrgUnits(List<OrgUnits> orgUnitsList,
            List<MeasureAggregations> measureAggregationsList)
        {
            OrgUnits currentOrgUnit = null;
            for (int i = 0; i < orgUnitsList.Count; i++)
            {
                currentOrgUnit = orgUnitsList[i];
                for (int j = 0; j < measureAggregationsList.Count; j++)
                {
                    if (measureAggregationsList[j].EntityType == "OrgUnit")
                    {
                        currentOrgUnit.MeasureAggregations.Add(JsonConverter.MeasureAggregations.CopyMeasureAggregation(measureAggregationsList[j]));
                    }
                }
                if (currentOrgUnit.MeasureAggregations.Count==0)
                {
                    currentOrgUnit.MeasureAggregations = null;
                }
            }
        }
    }
}