using System;
using System.Collections.Generic;
using System.IO;
using System.Runtime.InteropServices;
using Microsoft.Office.Interop.Excel;
using Newtonsoft.Json;
using Newtonsoft.Json.Serialization;

namespace JsonConverter
{
    static class Program
    {
        public static void Main(string[] args)
        {
            Console.WriteLine($"parameter count = {args.Length}");
            for (int i = 0; i < args.Length-1; i++)
            {
                Console.WriteLine($"Arg[{i}] = [{args[i]}]");
            }
            Application xlApp = new Application();
            Workbook xlWorkbook =
                xlApp.Workbooks.Open(@"C:\Users\Teresa\Desktop\InputForJson.xlsx");
            
            List<Sites> sitesList = Sites.GetSitesList(xlWorkbook);
            List<UserAssignments> userAssignmentsList = UserAssignments.GetUserAssignmentsList(xlWorkbook);
            List<MeasureAggregations> measureAggregationsList =
                MeasureAggregations.GetMeasureAggregationsList(xlWorkbook);
            List<Devices> devicesList = Devices.GetDevicesList(xlWorkbook);
            List<OrgUnits> orgUnitsList = OrgUnits.GetOrgUnitsList(xlWorkbook);
            List<Areas> areasList = Areas.GetAreasList(xlWorkbook);
            List<Adapters> adaptersList = Adapters.GetAdaptersList(xlWorkbook);
            List<ScriptSignals> scriptSignalsList = ScriptSignals.GetScriptSignalsList(xlWorkbook);
            List<Signals> signalsList = Signals.GetSignalsList(xlWorkbook);
            CompressionSettings compressionSettings = new CompressionSettings();
            
            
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
            
            Adapters.AssignUserAssignmentsToAdapters(adaptersList, userAssignmentsList);

            string jsonAdapters = JsonConvert.SerializeObject(adaptersList, new JsonSerializerSettings()
            {
                ContractResolver = new CamelCasePropertyNamesContractResolver(),
                Formatting = Formatting.Indented,
                NullValueHandling = NullValueHandling.Ignore
            });
            
            File.WriteAllText(@"C:\Users\Teresa\Desktop\Json\Adapters.json", "{\"adapters\":" + jsonAdapters + "}");
            
            Signals.AssignUserAssignmentsToSignals(signalsList, userAssignmentsList);
            Signals.AssignScriptSignalsToSignals(signalsList,scriptSignalsList);
            string jsonSignals = JsonConvert.SerializeObject(signalsList, new JsonSerializerSettings()
            {
                ContractResolver = new CamelCasePropertyNamesContractResolver(),
                Formatting = Formatting.Indented,
                NullValueHandling = NullValueHandling.Ignore
            });
            
            File.WriteAllText(@"C:\Users\Teresa\Desktop\Json\Signals.json", "{\"signals\":" + jsonSignals + "}");
            
            xlWorkbook.Close();
            xlApp.Quit();
        }
    }
}