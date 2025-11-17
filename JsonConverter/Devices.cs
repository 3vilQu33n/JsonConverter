using System;
using System.Collections.Generic;
using Excel = Microsoft.Office.Interop.Excel;
using Newtonsoft.Json;

namespace JsonConverter
{
    public class Devices
    {
        
        private List<UserAssignments> _userAssignments;
        [JsonIgnore]private bool IsFilled => !string.IsNullOrEmpty(Adapter);
        [JsonIgnore] private string EntityName { get; set; }
        private  string Adapter { get; set; }
        private  string Name { get; set; }
        private  string Alias { get; set; }
        private  string Description { get; set; }
        private  string Site { get; set; }
        private  string[] AreaPath { get; set; }

        private void SetAreaPath(string areaPath)
        {
            AreaPath = areaPath.Split('/');
            for (int i = 0; i < AreaPath.Length; i++)
            {
                AreaPath[i] = AreaPath[i].Trim();
            }
        }
        private  string[] OrgUnitPath { get; set; }

        private  void SetOrgUnitPath(string orgUnitPath)
        {
            OrgUnitPath = orgUnitPath.Split('/');
            for (int i = 0; i < OrgUnitPath.Length; i++)
            {
                OrgUnitPath[i] = OrgUnitPath[i].Trim();
            }
        }

        private  bool Visible { get; set; }

        private  void SetVisible(string visible)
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

        private  bool Active { get; set; }

        private  void SetActive(string active)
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

        private  string DeviceType { get; set; }
        private  string Manufacturer { get; set; }
        private  string Model { get; set; }
        private  string HwVersion { get; set; }
        private  string SwVersion { get; set; }
        private  string Configuration { get; set; }

        private void SetConfiguration(string configuration)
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
        private  int OverwriteEventPriorityValue { get; set; }

        private  void SetOverwriteEventPriorityValue(string overwriteEventPriorityValue)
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

        private  uint SuppressionMode { get; set; }

        private  void SetSuppressionMode(string suppressionMode)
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

        private bool SuppressAlarms { get; set; }

        private  void SetSuppressAlarms(string suppressAlarms)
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

        private  DateTime? SuppressionStartDate { get; set; }

        private  void SetSuppressionStartDate(string suppressionStartDate)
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

        private  DateTime? SuppressionEndDate { get; set; }

        private  void SetSuppressionEndDate(string suppressionEndDate)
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
            _userAssignments = new List<UserAssignments>();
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
                        currentDevice._userAssignments.Add(JsonConverter.UserAssignments.CopyUserAssignment(userAssignmentsList[j]));
                    }
                }
                
                if (currentDevice._userAssignments.Count==0)
                {
                    currentDevice._userAssignments = null;
                }
            }
            
            
        }
    }
}