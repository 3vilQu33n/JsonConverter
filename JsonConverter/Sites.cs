using System;
using System.Collections.Generic;
using Newtonsoft.Json;
using Excel = Microsoft.Office.Interop.Excel;

namespace JsonConverter
{
    public class Sites
    {
        public List<UserAssignments> UserAssignments;
        public List<MeasureAggregations> MeasureAggregations;
        [JsonIgnore] public bool IsFilled => !string.IsNullOrEmpty(Name);


        [JsonIgnore] string WorksheetName { get; set; }
        public string Name { get; set; }
        public string AddressLine { get; set; }
        public  string PostalCode { get; set; }
        public  string City { get; set; }
        public  string Country { get; set; }
        public   double Latitude { get; set; }

        public  void SetLatitude(string latitude)
        {
            try
            {
                double convertedValue = Convert.ToDouble(latitude);
                Latitude = convertedValue;
            }
            catch (Exception e)
            {
                Latitude = 0;
            }
        }

        public  double Longitude { get; set; }

        public  void SetLongitude(string longitude)
        {
            try
            {
                double convertedValue = Convert.ToDouble(longitude);
                Longitude = convertedValue;
            }
            catch
            {
                Longitude = 0;
            }
        }

        public  string SiteType { get; set; }
        public  string Subpage { get; set; }

        public Sites()
        {
            UserAssignments = new List<UserAssignments>();
            MeasureAggregations = new List<MeasureAggregations>();
        }
        
        public static List<Sites> GetSitesList(Excel.Workbook dasWorkbook)
        {
            Excel.Worksheet localWorksheet = dasWorkbook.Worksheets[ExcelVariables.Sites.worksheetName] as Excel.Worksheet;
            List<Sites> sitesList = new List<Sites>();

            if (localWorksheet != null)
            {
                localWorksheet.Activate();
                int colCount = ExcelFunctions.LastColumnTotal(localWorksheet);
                int rowCount = ExcelFunctions.LastRowTotal(localWorksheet);


                for (int row = 1; row <= rowCount; row++)
                {
                    if (row > 1)
                    {
                        Sites sites = new Sites();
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

                                    if (header == ExcelVariables.Sites.city)
                                    {
                                        sites.City = ((Excel.Range)localWorksheet.Cells[row, column]).Value.ToString();
                                    }
                                    else if (header == ExcelVariables.Sites.country)
                                    {
                                        sites.Country = ((Excel.Range)localWorksheet.Cells[row, column]).Value.ToString();
                                    }
                                    else if (header == ExcelVariables.Sites.latitude)
                                    {
                                        sites.SetLatitude(((Excel.Range)localWorksheet.Cells[row, column]).Value.ToString());
                                    }
                                    else if (header == ExcelVariables.Sites.longitude)
                                    {
                                        sites.SetLongitude(((Excel.Range)localWorksheet.Cells[row, column]).Value.ToString());
                                    }
                                    else if (header == ExcelVariables.Sites.name)
                                    {
                                        sites.Name = ((Excel.Range)localWorksheet.Cells[row, column]).Value.ToString();
                                    }
                                    else if (header == ExcelVariables.Sites.subpage)
                                    {
                                        sites.Subpage = ((Excel.Range)localWorksheet.Cells[row, column]).Value.ToString();
                                    }
                                    else if (header == ExcelVariables.Sites.addressLine)
                                    {
                                        sites.AddressLine = ((Excel.Range)localWorksheet.Cells[row, column]).Value.ToString();
                                    }
                                    else if (header == ExcelVariables.Sites.postalCode)
                                    {
                                        sites.PostalCode = ((Excel.Range)localWorksheet.Cells[row, column]).Value.ToString();
                                    }
                                    else if (header == ExcelVariables.Sites.siteType)
                                    {
                                        sites.SiteType = ((Excel.Range)localWorksheet.Cells[row, column]).Value.ToString();
                                    }
                                    
                                }
                                catch (Exception e)
                                {
                                    Console.WriteLine(e);
                                    throw;
                                }
                            }
                        }

                        if (sites.IsFilled)
                        {
                            sitesList.Add(sites);
                        }
                    }
                }
            }
            return sitesList;
        }
        
        public static void AssignUserAssignmentsToSites(List<Sites> sitesList, List<UserAssignments> userAssignmentsList)
        {
            Sites currentSite = null;
            for (int i = 0; i < sitesList.Count; i++)
            {
                currentSite = sitesList[i];
                for (int j = 0; j < userAssignmentsList.Count; j++)
                {
                    if (userAssignmentsList[j].EntityType == "Site" &&
                        userAssignmentsList[j].EntityName == currentSite.Name)
                    {
                        currentSite.UserAssignments.Add(JsonConverter.UserAssignments.CopyUserAssignment(userAssignmentsList[j]));
                    }
                }
                if (currentSite.UserAssignments.Count==0)
                {
                    currentSite.UserAssignments = null;
                }
            }
        }
        
        public static void AssignMeasureAggregationsToSites(List<Sites> sitesList,
            List<MeasureAggregations> measureAggregationsList)
        {
            Sites currentSite = null;
            for (int i = 0; i < sitesList.Count; i++)
            {
                currentSite = sitesList[i];
                for (int j = 0; j < measureAggregationsList.Count; j++)
                {
                    if (measureAggregationsList[j].EntityType == "Site" &&
                        measureAggregationsList[j].EntityName == currentSite.Name)
                    {
                        currentSite.MeasureAggregations.Add(
                            JsonConverter.MeasureAggregations.CopyMeasureAggregation(measureAggregationsList[j]));;
                    }
                }
                if (currentSite.MeasureAggregations.Count==0)
                {
                    currentSite.MeasureAggregations = null;
                }
            } 
        }
        
    }
}