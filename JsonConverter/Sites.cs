using System;
using System.Collections.Generic;
using Newtonsoft.Json;
using Excel = Microsoft.Office.Interop.Excel;

namespace JsonConverter
{
    public class Sites
    {
        private List<UserAssignments> _userAssignments;
        private List<MeasureAggregations> _measureAggregations;
        [JsonIgnore] public bool IsFilled => !string.IsNullOrEmpty(Name);


        [JsonIgnore] string WorksheetName { get; set; }
        private string Name { get; set; }
        private string AddressLine { get; set; }
        private string PostalCode { get; set; }
        private  string City { get; set; }
        private  string Country { get; set; }
        private   double Latitude { get; set; }

        private  void SetLatitude(string latitude)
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

        private  double Longitude { get; set; }

        private  void SetLongitude(string longitude)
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

        private  string SiteType { get; set; }
        private  string Subpage { get; set; }

        public Sites()
        {
            _userAssignments = new List<UserAssignments>();
            _measureAggregations = new List<MeasureAggregations>();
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
                        currentSite._userAssignments.Add(JsonConverter.UserAssignments.CopyUserAssignment(userAssignmentsList[j]));
                    }
                }
                if (currentSite._userAssignments.Count==0)
                {
                    currentSite._userAssignments = null;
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
                        currentSite._measureAggregations.Add(
                            JsonConverter.MeasureAggregations.CopyMeasureAggregation(measureAggregationsList[j]));;
                    }
                }
                if (currentSite._measureAggregations.Count==0)
                {
                    currentSite._measureAggregations = null;
                }
            } 
        }
        
    }
}