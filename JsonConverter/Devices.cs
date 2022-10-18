using System;
using System.Collections.Generic;
using Excel = Microsoft.Office.Interop.Excel;
using Newtonsoft.Json;

namespace JsonConverter
{
    public class Devices
    {
        
        public List<UserAssignments> UserAssignments;
        [JsonIgnore]public bool IsFilled => !string.IsNullOrEmpty(Adapter);
        [JsonIgnore] public string EntityName { get; set; }
        public  string Adapter { get; set; }
        public  string Name { get; set; }
        public  string Alias { get; set; }
        public  string Description { get; set; }
        public  string Site { get; set; }
        public  string[] AreaPath { get; set; }

        public void SetAreaPath(string areaPath)
        {
            AreaPath = areaPath.Split('/');
            for (int i = 0; i < AreaPath.Length; i++)
            {
                AreaPath[i] = AreaPath[i].Trim();
            }
        }
        public  string[] OrgUnitPath { get; set; }

        public  void SetOrgUnitPath(string orgUnitPath)
        {
            OrgUnitPath = orgUnitPath.Split('/');
            for (int i = 0; i < OrgUnitPath.Length; i++)
            {
                OrgUnitPath[i] = OrgUnitPath[i].Trim();
            }
        }

        public  bool Visible { get; set; }

        public  void SetVisible(string visible)
        {
            try
            {
                bool convertedValue = Convert.ToBoolean(visible);
                Visible = convertedValue;
            }
            catch (Exception e)
            {
                Visible = false;
            }
        }

        public  bool Active { get; set; }

        public  void SetActive(string active)
        {
            try
            {
                bool convertedValue = Convert.ToBoolean(active);
                Active = convertedValue;
            }
            catch (Exception e)
            {
                Active = false;
            }
        }

        public  string DeviceType { get; set; }
        public  string Manufacturer { get; set; }
        public  string Model { get; set; }
        public  string HwVersion { get; set; }
        public  string SwVersion { get; set; }
        public  string Configuration { get; set; }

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
        public  int OverwriteEventPriorityValue { get; set; }

        public  void SetOverwriteEventPriorityValue(string overwriteEventPriorityValue)
        {
            try
            {
                int convertedValue = Convert.ToInt32(overwriteEventPriorityValue);
                OverwriteEventPriorityValue = convertedValue;
            }
            catch (Exception e)
            {
                OverwriteEventPriorityValue = 0;
            }
        }

        public  uint SuppressionMode { get; set; }

        public  void SetSuppressionMode(string suppressionMode)
        {
            try
            {
                uint convertedValue = Convert.ToUInt16(suppressionMode);
                SuppressionMode = convertedValue;
            }
            catch (Exception e)
            {
                SuppressionMode = 0;
            }
        }

        public bool SuppressAlarms { get; set; }

        public  void SetSuppressAlarms(string suppressAlarms)
        {
            try
            {
                bool convertedValue = Convert.ToBoolean(suppressAlarms);
                SuppressAlarms = convertedValue;
            }
            catch (Exception e)
            {
                SuppressAlarms = false;
            }
        }

        public  DateTime? SuppressionStartDate { get; set; }

        public  void SetSuppressionStartDate(string suppressionStartDate)
        {
            try
            {
                DateTime convertedValue = Convert.ToDateTime(suppressionStartDate);
                SuppressionStartDate = convertedValue;
            }
            catch (Exception e)
            {
               SuppressionStartDate = null;
            }
        }

        public  DateTime? SuppressionEndDate { get; set; }

        public  void SetSuppressionEndDate(string suppressionEndDate)
        {
            try
            {
                DateTime convertedValue = Convert.ToDateTime(suppressionEndDate);
                SuppressionEndDate = convertedValue;
            }
            catch (Exception e)
            {
                SuppressionEndDate = null;
            }
        }

        public Devices()
        {
            UserAssignments = new List<UserAssignments>();
        }

        public static List<Devices> GetDevicesList(Excel.Workbook dasWorkbook)
        {
            Excel.Worksheet localWorksheet =
                (dasWorkbook.Worksheets[ExcelVariables.Devices.worksheetName] as Excel.Worksheet);
            List<Devices> devicesList = new List<Devices>();
            if (localWorksheet != null)
            {
                localWorksheet.Activate();
                int rowCount = ExcelFunctions.LastRowTotal(localWorksheet);
                int colCount = ExcelFunctions.LastColumnTotal(localWorksheet);

                for (int row = 1; row <= rowCount; row++)
                {
                    if (row > 1)
                    {
                        Devices devices = new Devices();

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

                                    if (header == ExcelVariables.Devices.active)
                                    {
                                        devices.SetActive(((Excel.Range)localWorksheet.Cells[row, column]).Value.ToString());
                                    }
                                    else if (header == ExcelVariables.Devices.adapter)
                                    {
                                        devices.Adapter = ((Excel.Range)localWorksheet.Cells[row, column]).Value.ToString();
                                    }
                                    else if (header == ExcelVariables.Devices.alias)
                                    {
                                        devices.Alias = ((Excel.Range)localWorksheet.Cells[row, column]).Value.ToString();
                                    }
                                    else if (header == ExcelVariables.Devices.configuration)
                                    {
                                        devices.SetConfiguration(((Excel.Range)localWorksheet.Cells[row, column]).Value.ToString());
                                    }
                                    else if (header == ExcelVariables.Devices.description)
                                    {
                                        devices.Description = ((Excel.Range)localWorksheet.Cells[row, column]).Value.ToString();
                                    }
                                    else if (header == ExcelVariables.Devices.manufacturer)
                                    {
                                        devices.Manufacturer = ((Excel.Range)localWorksheet.Cells[row, column]).Value.ToString();
                                    }
                                    else if (header == ExcelVariables.Devices.model)
                                    {
                                        devices.Model = ((Excel.Range)localWorksheet.Cells[row, column]).Value.ToString();
                                    }
                                    else if (header == ExcelVariables.Devices.name)
                                    {
                                        devices.Name = ((Excel.Range)localWorksheet.Cells[row, column]).Value.ToString();
                                    }
                                    else if (header == ExcelVariables.Devices.site)
                                    {
                                        devices.Site = ((Excel.Range)localWorksheet.Cells[row, column]).Value.ToString();
                                    }
                                    else if (header == ExcelVariables.Devices.visible)
                                    {
                                        devices.SetVisible(((Excel.Range)localWorksheet.Cells[row, column]).Value.ToString());
                                    }
                                    else if (header == ExcelVariables.Devices.areaPath)
                                    {
                                        devices.SetAreaPath(((Excel.Range)localWorksheet.Cells[row, column]).Value.ToString());
                                    }
                                    else if (header == ExcelVariables.Devices.deviceType)
                                    {
                                        devices.DeviceType = ((Excel.Range)localWorksheet.Cells[row, column]).Value.ToString();
                                    }
                                    else if (header == ExcelVariables.Devices.hwVersion)
                                    {
                                        devices.HwVersion = ((Excel.Range)localWorksheet.Cells[row, column]).Value.ToString();
                                    }
                                    else if (header == ExcelVariables.Devices.suppressAlarm)
                                    {
                                        devices.SetSuppressAlarms(((Excel.Range)localWorksheet.Cells[row, column]).Value.ToString());
                                    }
                                    else if (header == ExcelVariables.Devices.suppressionMode)
                                    {
                                        devices.SetSuppressionMode(((Excel.Range)localWorksheet.Cells[row, column]).Value.ToString());
                                    }
                                    else if (header == ExcelVariables.Devices.swVersion)
                                    {
                                        devices.SwVersion = ((Excel.Range)localWorksheet.Cells[row, column]).Value.ToString();
                                    }
                                    else if (header == ExcelVariables.Devices.orgUnitPath)
                                    {
                                        devices.SetOrgUnitPath(((Excel.Range)localWorksheet.Cells[row, column]).Value.ToString());
                                    }
                                    else if (header == ExcelVariables.Devices.suppressionEndDate)
                                    {
                                        devices.SetSuppressionEndDate(((Excel.Range)localWorksheet.Cells[row, column]).Value.ToString());
                                    }
                                    else if (header == ExcelVariables.Devices.suppressionStartDate)
                                    {
                                        devices.SetSuppressionStartDate(((Excel.Range)localWorksheet.Cells[row, column]).Value.ToString());
                                    }
                                    else if (header == ExcelVariables.Devices.overwriteEventPriorityValue)
                                    {
                                        devices.SetOverwriteEventPriorityValue(((Excel.Range)localWorksheet.Cells[row, column]).Value.ToString());
                                    }
                                    else if (header == ExcelVariables.Devices.entityName)
                                    {
                                        devices.EntityName = ((Excel.Range)localWorksheet.Cells[row, column]).Value.ToString();
                                    }
                                    
                                }
                                catch (Exception e)
                                {
                                    Console.WriteLine(e);
                                    throw;
                                }
                            }
                        }

                        if (devices.IsFilled)
                        {
                            devicesList.Add(devices);
                        }
                    }
                }
                
            }

            return devicesList;
        }
        
        public static void AssignUserAssignmentsToDevices(List<Devices> devicesList,
            List<UserAssignments> userAssignmentsList)
        {
            Devices currentDevice = null;
            for (int i = 0; i < devicesList.Count; i++)
            {
                currentDevice = devicesList[i];
                for (int j = 0; j < userAssignmentsList.Count; j++)
                {
                    if (userAssignmentsList[j].EntityType == "Device" && userAssignmentsList[j].EntityName == currentDevice.Site)
                    {
                        currentDevice.UserAssignments.Add(JsonConverter.UserAssignments.CopyUserAssignment(userAssignmentsList[j]));
                    }
                }
                
                if (currentDevice.UserAssignments.Count==0)
                {
                    currentDevice.UserAssignments = null;
                }
            }
            
            
        }
    }
}