using System;
using System.Collections.Generic;
using Newtonsoft.Json;
using Excel = Microsoft.Office.Interop.Excel;


namespace JsonConverter
{
    public class UserAssignments
    {
        [JsonIgnore] private bool IsFilled => !string.IsNullOrEmpty(EntityName);
        [JsonIgnore] public  string EntityName { get; set; }
        [JsonIgnore] public  string EntityType { get; set; }
        private string UserName { get; set; }
        private string[] RoleNames { get; set; }

        private  void SetRoleNames(string roleNames)
        {
            RoleNames = roleNames.Split(',');
            for (int i = 0; i < RoleNames.Length; i++)
            {
                if (RolePackageName == null || (RolePackageName != null && RolePackageName.Length == 0))
                {
                    RoleNames[i] = RoleNames[i].Trim();
                }
            }
        }
        
        

        private string RolePackageName { get; set; }

        private void SetRolePackageName(string rolePackageName)
        {
            if (RoleNames == null || (RoleNames != null && RoleNames.Length == 0))
            {
                RolePackageName = rolePackageName;
            }
        }

        public static List<UserAssignments> GetUserAssignmentsList(Excel.Workbook dasWorkbook)
        {
            Excel.Worksheet localWorksheet =
                (dasWorkbook.Worksheets[ExcelVariables.UserAssignments.worksheetName] as Excel.Worksheet);
            List<UserAssignments> userAssignmentsList = new List<UserAssignments>();
            if (localWorksheet != null)
            {
                localWorksheet.Activate();
                int rowCount = ExcelFunctions.LastRowTotal(localWorksheet);
                int colCount = ExcelFunctions.LastColumnTotal(localWorksheet);

                for (int row = 1; row <= rowCount; row++)
                {
                    if (row > 1)
                    {
                        UserAssignments userAssignments = new UserAssignments();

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

                                    if (header == ExcelVariables.UserAssignments.entityName)
                                    {
                                        userAssignments.EntityName = ((Excel.Range)localWorksheet.Cells[row, column]).Value.ToString();
                                    }
                                    else if (header == ExcelVariables.UserAssignments.entityType)
                                    {
                                        userAssignments.EntityType = ((Excel.Range)localWorksheet.Cells[row, column]).Value.ToString();
                                    }
                                    else if (header == ExcelVariables.UserAssignments.roleNames)
                                    {
                                        userAssignments.SetRoleNames(((Excel.Range)localWorksheet.Cells[row, column]).Value.ToString());
                                    }
                                    else if (header == ExcelVariables.UserAssignments.userName)
                                    {
                                        userAssignments.UserName = ((Excel.Range)localWorksheet.Cells[row, column]).Value.ToString();
                                    }
                                    else if (header == ExcelVariables.UserAssignments.rolePackageName)
                                    {
                                        userAssignments.RolePackageName = ((Excel.Range)localWorksheet.Cells[row, column]).Value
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

                        if (userAssignments.IsFilled)
                        {
                            userAssignmentsList.Add(userAssignments);
                        }
                    }
                }
            }

            return userAssignmentsList;
        }
        public static UserAssignments CopyUserAssignment(UserAssignments original)
        {
            UserAssignments copy = new UserAssignments();
            copy.EntityName = original.EntityName;
            if (original.RoleNames != null)
            {
                copy.RoleNames = new string[original.RoleNames.Length];
                original.RoleNames.CopyTo(copy.RoleNames,0);   
            }
            copy.SetRolePackageName(original.RolePackageName); 
            copy.UserName = original.UserName;
            return copy;
        }

    }
}