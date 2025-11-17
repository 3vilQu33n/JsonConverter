using System;
using System.Collections.Generic;
using Newtonsoft.Json;
using Excel = Microsoft.Office.Interop.Excel;

namespace JsonConverter
{
    public class Areas
    {
          [JsonIgnore] private bool IsFilled => !string.IsNullOrEmpty(SiteName);
          private List<UserAssignments> _userAssignments;
          private List<MeasureAggregations> _measureAggregations;
          private  string SiteName { get; set; }

          private  string[] Path { get; set; }

          private  void SetPath(string path)
          {
              Path = path.Split('/');
              for (int i = 0; i < Path.Length; i++)
              {
                  Path[i] = Path[i].Trim();
              }
          }

          private  string Page { get; set; }

          public Areas()
          {
              _userAssignments = new List<UserAssignments>();
              _measureAggregations = new List<MeasureAggregations>();
          }

          public static List<Areas> GetAreasList(Excel.Workbook dasWorkbook)
          {
              Excel.Worksheet localWorksheet =
                  (dasWorkbook.Worksheets[ExcelVariables.Areas.worksheetName] as Excel.Worksheet);
              List<Areas> areasList = new List<Areas>();
              if (localWorksheet != null)
              {
                  localWorksheet.Activate();
                  int colCount = ExcelFunctions.LastColumnTotal(localWorksheet);
                  int rowCount = ExcelFunctions.LastRowTotal(localWorksheet);

                  for (int row = 1; row <= rowCount; row++)
                  {
                      if (row > 1)
                      {
                          Areas areas = new Areas();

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

                                      if (header == ExcelVariables.Areas.page)
                                      {
                                          areas.Page = ((Excel.Range)localWorksheet.Cells[row, column]).Value.ToString();
                                      }
                                      else if (header == ExcelVariables.Areas.path)
                                      {
                                          areas.SetPath(((Excel.Range)localWorksheet.Cells[row, column]).Value.ToString());
                                      }
                                      else if (header == ExcelVariables.Areas.siteName)
                                      {
                                          areas.SiteName = ((Excel.Range)localWorksheet.Cells[row, column]).Value.ToString();
                                      }
                                  }
                                  catch (Exception e)
                                  {
                                      Console.WriteLine(e);
                                      throw;
                                  }
                              }
                          }

                          if (areas.IsFilled)
                          {
                              areasList.Add(areas);
                          }
                      }
                  }
              }

              return areasList;
          }

          public static void AssignUserAssignmentsToAreas(List<Areas> areasList,
              List<UserAssignments> userAssignmentsList)
          {
              Areas currentArea = null;
              for (int i = 0; i < areasList.Count; i++)
              {
                  currentArea = areasList[i];
                  for (int j = 0; j < userAssignmentsList.Count; j++)
                  {
                      if (userAssignmentsList[j].EntityType == "Area" && userAssignmentsList[j].EntityName == currentArea.SiteName)
                      {
                          currentArea._userAssignments.Add(JsonConverter.UserAssignments.CopyUserAssignment(userAssignmentsList[j]));
                      }
                  }
                  if (currentArea._userAssignments.Count==0)
                  {
                      currentArea._userAssignments = null;
                  }
              }
          }

          public static void AssignMeasureAggregationsToAreas(List<Areas> areasList,
              List<MeasureAggregations> measureAggregationsList)
          {
              Areas currentArea = null;
              for (int i = 0; i < areasList.Count; i++)
              {
                  currentArea = areasList[i];
                  for (int j = 0; j < measureAggregationsList.Count; j++)
                  {
                      if (measureAggregationsList[j].EntityType == "Area" && measureAggregationsList[j].EntityName == currentArea.SiteName)
                      {
                          currentArea._measureAggregations.Add(JsonConverter.MeasureAggregations.CopyMeasureAggregation(measureAggregationsList[j]));
                      }
                  }
                  if (currentArea._measureAggregations.Count==0)
                  {
                      currentArea._measureAggregations = null;
                  }
              }
          }

    }
}