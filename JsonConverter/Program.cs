using System.Collections.Generic;
using System.IO;
using Microsoft.Office.Interop.Excel;
using Newtonsoft.Json;
using Newtonsoft.Json.Serialization;

namespace JsonConverter
{
    static class Program
    {
        public static void Main(string[] args)
        {
            Application xlApp = new Application();
            Workbook xlWorkbook =
                xlApp.Workbooks.Open(@"C:\Users\Teresa\Desktop\Master_data_file_WEST_20211214.xlsx");

            List<Sites> sitesList = Sites.GetSitesList(xlWorkbook);
            List<UserAssignments> userAssignmentsList = UserAssignments.GetUserAssignmentsList(xlWorkbook);
            List<MeasureAggregations> measureAggregationsList =
                MeasureAggregations.GetMeasureAggregationsList(xlWorkbook);
            List<Devices> devicesList = Devices.GetDevicesList(xlWorkbook);
            List<OrgUnits> orgUnitsList = OrgUnits.GetOrgUnitsList(xlWorkbook);
            List<Areas> areasList = Areas.GetAreasList(xlWorkbook);
            
            Sites.AssignUserAssignmentsToSites(sitesList, userAssignmentsList);
            Sites.AssignMeasureAggregationsToSites(sitesList, measureAggregationsList);
            
            string jsonSites = JsonConvert.SerializeObject(sitesList, new JsonSerializerSettings()
            {
                ContractResolver = new CamelCasePropertyNamesContractResolver(),
                Formatting = Formatting.Indented,
                NullValueHandling = NullValueHandling.Ignore,
                DateFormatHandling = DateFormatHandling.IsoDateFormat
            });
            
            File.WriteAllText(@"C:\Users\Teresa\Desktop\Json\Sites.json", "{\"sites\":" + jsonSites + "}");
            
            Devices.AssignUserAssignmentsToDevices(devicesList, userAssignmentsList);
            
            string jsonDevices = JsonConvert.SerializeObject(devicesList, new JsonSerializerSettings()
            {
                ContractResolver = new CamelCasePropertyNamesContractResolver(),
                Formatting = Formatting.Indented,
                NullValueHandling = NullValueHandling.Ignore,
                DateFormatHandling = DateFormatHandling.IsoDateFormat
            });
            
            File.WriteAllText(@"C:\Users\Teresa\Desktop\Json\Devices.json", "{\"devices\":" + jsonDevices + "}");
            
            Areas.AssignUserAssignmentsToAreas(areasList, userAssignmentsList);
            Areas.AssignMeasureAggregationsToAreas(areasList, measureAggregationsList);
            
            string jsonAreas = JsonConvert.SerializeObject(areasList, new JsonSerializerSettings()
            {
                ContractResolver = new CamelCasePropertyNamesContractResolver(),
                Formatting = Formatting.Indented,
                NullValueHandling = NullValueHandling.Ignore,
                DateFormatHandling = DateFormatHandling.IsoDateFormat
            });
            
            File.WriteAllText(@"C:\Users\Teresa\Desktop\Json\Areas.json", "{\"areas\":" + jsonAreas + "}");
            
            OrgUnits.AssignUserAssignmentsToOrgUnits(orgUnitsList, userAssignmentsList);
            OrgUnits.AssignMeasureAggregationsToOrgUnits(orgUnitsList, measureAggregationsList);

            string jsonOrgUnits = JsonConvert.SerializeObject(orgUnitsList, new JsonSerializerSettings()
            {
                ContractResolver = new CamelCasePropertyNamesContractResolver(),
                Formatting = Formatting.Indented,
                NullValueHandling = NullValueHandling.Ignore,
                DateFormatHandling = DateFormatHandling.IsoDateFormat
            });
            
            File.WriteAllText(@"C:\Users\Teresa\Desktop\Json\OrgUnits.json", "{\"orgUnits\":" + jsonOrgUnits + "}");

            xlWorkbook.Close();
            xlApp.Quit();
        }
    }
}