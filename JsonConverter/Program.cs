using System;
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
            FileInfo sourceFilePath = null;
            DirectoryInfo outputFilePath;

            //Path for Drag and Drop
            
            if (args.Length > 0)
            {
                if (Path.HasExtension(".xlsx"))
                {
                    sourceFilePath = new FileInfo(args[0]);
                }
                else
                {
                    Console.WriteLine("Invalid FileExtension, " +
                                      "Expected: *.xlsx" +
                                      "Found: *" + Path.GetExtension(sourceFilePath.ToString()));
                }
            }
            else
            {
                return;
            }


            if (args.Length > 1)
            {
                outputFilePath = new DirectoryInfo(args[1]);
            }
            else
            {
                outputFilePath = sourceFilePath.Directory;
            }

            Console.WriteLine(sourceFilePath);
            
            // Start ExcelApplication
            Application xlApp = new Application();
            
            // Open Workbook
            Workbook xlWorkbook =
                xlApp.Workbooks.Open(sourceFilePath.FullName);
            
            // Calling the methods with xlWorkbook as passing parameter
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
            CompressionSettings compressionSettings = CompressionSettings.GetCompressionSettings(xlWorkbook);
            
            
            // calling the assign methods with sitesList and userAssignmentsList as passing Parameter
            Sites.AssignUserAssignmentsToSites(sitesList, userAssignmentsList);
            Sites.AssignMeasureAggregationsToSites(sitesList, measureAggregationsList);
            
            // serializing the Object
            string jsonSites = JsonConvert.SerializeObject(sitesList, new JsonSerializerSettings()
            {
                ContractResolver = new CamelCasePropertyNamesContractResolver(),
                Formatting = Formatting.Indented,
                NullValueHandling = NullValueHandling.Ignore,
                DateFormatHandling = DateFormatHandling.IsoDateFormat
            });
            
            // Output as Json File
            Console.WriteLine(outputFilePath);
            File.WriteAllText(Path.Combine(outputFilePath.ToString(), "outputSites.json"), "{\"sites\":" + jsonSites + "}");

            
            Devices.AssignUserAssignmentsToDevices(devicesList, userAssignmentsList);
            
            string jsonDevices = JsonConvert.SerializeObject(devicesList, new JsonSerializerSettings()
            {
                ContractResolver = new CamelCasePropertyNamesContractResolver(),
                Formatting = Formatting.Indented,
                NullValueHandling = NullValueHandling.Ignore,
                DateFormatHandling = DateFormatHandling.IsoDateFormat
            });


            File.WriteAllText(Path.Combine(outputFilePath.ToString(), "outputDevices.json"), "{\"devices\":" + jsonDevices + "}");
            
            Areas.AssignUserAssignmentsToAreas(areasList, userAssignmentsList);
            Areas.AssignMeasureAggregationsToAreas(areasList, measureAggregationsList);
            
            string jsonAreas = JsonConvert.SerializeObject(areasList, new JsonSerializerSettings()
            {
                ContractResolver = new CamelCasePropertyNamesContractResolver(),
                Formatting = Formatting.Indented,
                NullValueHandling = NullValueHandling.Ignore,
                DateFormatHandling = DateFormatHandling.IsoDateFormat
            });
            
            File.WriteAllText(Path.Combine(outputFilePath.ToString(), "outputAreas.json"), "{\"areas\":" + jsonAreas + "}");
            
            OrgUnits.AssignUserAssignmentsToOrgUnits(orgUnitsList, userAssignmentsList);
            OrgUnits.AssignMeasureAggregationsToOrgUnits(orgUnitsList, measureAggregationsList);
            
            string jsonOrgUnits = JsonConvert.SerializeObject(orgUnitsList, new JsonSerializerSettings()
            {
                ContractResolver = new CamelCasePropertyNamesContractResolver(),
                Formatting = Formatting.Indented,
                NullValueHandling = NullValueHandling.Ignore,
                DateFormatHandling = DateFormatHandling.IsoDateFormat
            });
            
            File.WriteAllText(Path.Combine(outputFilePath.ToString(), "outputOrgUnits.json"), "{\"orgUnits\":" + jsonOrgUnits + "}");
            
            Adapters.AssignUserAssignmentsToAdapters(adaptersList, userAssignmentsList);

            string jsonAdapters = JsonConvert.SerializeObject(adaptersList, new JsonSerializerSettings()
            {
                ContractResolver = new CamelCasePropertyNamesContractResolver(),
                Formatting = Formatting.Indented,
                NullValueHandling = NullValueHandling.Ignore
            });
            
            File.WriteAllText(Path.Combine(outputFilePath.ToString(), "outputAdapters.json"), "{\"adapters\":" + jsonAdapters + "}");
            
            Signals.AssignUserAssignmentsToSignals(signalsList, userAssignmentsList);
            Signals.AssignScriptSignalsToSignals(signalsList, scriptSignalsList);
            string jsonSignals = JsonConvert.SerializeObject(signalsList, new JsonSerializerSettings()
            {
                ContractResolver = new CamelCasePropertyNamesContractResolver(),
                Formatting = Formatting.Indented,
                NullValueHandling = NullValueHandling.Ignore
            });
            
            File.WriteAllText(Path.Combine(outputFilePath.ToString(), "outputSignals.json"), "{\"signals\":" + jsonSignals + "}");
            
            xlWorkbook.Close();
            xlApp.Quit();
        }
    }
}