using System;
using System.Collections.Generic;
using Newtonsoft.Json;
using Excel = Microsoft.Office.Interop.Excel;

namespace JsonConverter
{
    public class Signals
    {
        private List<UserAssignments> _userAssignments;
        private List<ScriptSignals> _scriptSignals;
        private CompressionSettings _compressionSettings;
        [JsonIgnore] private bool IsFilled => !string.IsNullOrEmpty(Name);
        private bool Active { get; set; }
        

        public void SetActive(string active)
        {
            try
            {
                bool convertedeValue = Convert.ToBoolean(active);
                Active = convertedeValue;
            }
            catch (Exception e)
            {
                Active = true;
            }
        }
        private string DeviceName { get; set; }
        private string Name { get; set; }
        private string Alias { get; set; }
        private string Description { get; set; }
        private double Counter { get; set; }

        private void SetCounter(string counter)
        {
            try
            {
                double convertedValue = Convert.ToDouble(counter);
                Counter = convertedValue;
            }
            catch (Exception e)
            {
                Counter = 0;
            }
        }
        private double CounterOverflow { get; set; }

        private void SetCounterOverflow(string counterOverflow)
        {
            try
            {
                double convertedValue = Convert.ToDouble(counterOverflow);
                CounterOverflow = convertedValue;
            }
            catch (Exception e)
            {
                CounterOverflow = 0;
            }
        }
        private string Type { get; set; }
        private string Configuration { get; set; }
        private double Factor { get; set; }

        private void SetFactor(string factor)
        {
            try
            {
                double convertedValue = Convert.ToDouble(factor);
                Factor = convertedValue;
            }
            catch (Exception e)
            {
                Factor = 1;
            }
        }
        private double ConversionFactorFrom { get; set; }

        private void SetConversionFactorFrom(string conversionFactorFrom)
        {
            try
            {
                double convertedValue = Convert.ToDouble(conversionFactorFrom);
                ConversionFactorFrom = convertedValue;
            }
            catch (Exception e)
            {
                ConversionFactorFrom = 0;
            }
        }
        private double ConversionFactorTo { get; set; }

        private void SetConversionFactorTo(string conversionFactorTo)
        {
            try
            {
                double convertedValue = Convert.ToDouble(conversionFactorTo);
                ConversionFactorTo = convertedValue;
            }
            catch (Exception e)
            {
                ConversionFactorTo = 0;
            }
        }
        private double Deadband { get; set; }

        private void SetDeadband(string dadband)
        {
            try
            {
                double convertedValue = Convert.ToDouble(dadband);
                Deadband = convertedValue;
            }
            catch (Exception e)
            {
                Deadband = 0;
            }
        }
        
        private int TimeDeadband { get; set; }

        private void SetTimeDeadband(string timeDeadband)
        {
            try
            {
                int convertedValue = Convert.ToInt32(timeDeadband);
                TimeDeadband = convertedValue;
            }
            catch (Exception e)
            {
                TimeDeadband = 0;
            }
        }
        private double PlausibilityDelta { get; set; }

        private void SetPlausibilityDelta(string plausibilityDelta)
        {
            try
            {
                double convertedValue = Convert.ToDouble(plausibilityDelta);
                PlausibilityDelta = convertedValue;
            }
            catch (Exception e)
            {
                PlausibilityDelta = 0;
            }
        }
        private int GapInterval { get; set; }

        private void SetGapInterval(string gapInterval)
        {
            try
            {
                int convertedValue = Convert.ToInt32(gapInterval);
                GapInterval = convertedValue;
            }
            catch (Exception e)
            {
                GapInterval = 0;
            }
        }
        private bool Interpolate { get; set; }

        private void SetInterpolate(string interpolate)
        {
            try
            {
                bool convertedValue = Convert.ToBoolean(interpolate);
                Interpolate = convertedValue;
            }
            catch (Exception e)
            {
                Interpolate = false;
            }
        }
        private int InactivityInterval { get; set; }

        private void SetInactivityInterval(string inactivityInterval)
        {
            try
            {
                int convertedValue = Convert.ToInt32(inactivityInterval);
                InactivityInterval = convertedValue;
            }
            catch (Exception e)
            {
                InactivityInterval = 0;
            }
        }
        private bool Log { get; set; }

        private void SetLog(string log)
        {
            try
            {
                bool convertedValue = Convert.ToBoolean(log);
                Log = convertedValue;
            }
            catch (Exception e)
            {
                Log = true;
            }
        }
        private bool Stream { get; set; }

        private void SetStream(string stream)
        {
            try
            {
                bool convertedValue = Convert.ToBoolean(stream);
                Stream = convertedValue;
            }
            catch (Exception e)
            {
                Stream = false;
            }
        }
        
        private int Mode { get; set; }

        private void SetMode(string mode)
        {
            try
            {
                int convertedValue = Convert.ToInt32(mode);
                Mode = convertedValue;
            }
            catch (Exception e)
            {
                Mode = 0;
            }
        }
        private int Script { get; set; }

        private void SetScript(string script)
        {
            try
            {
                int convertedValue = Convert.ToInt32(script);
                Script = convertedValue;
            }
            catch (Exception e)
            {
                Script = 0;
            }
        }
        private int ReadAccess { get; set; }

        private void SetReadAccess(string readAccess)
        {
            try
            {
                int convertedValue = Convert.ToInt32(readAccess);
                ReadAccess = convertedValue;
            }
            catch (Exception e)
            {
                ReadAccess = 2;
            }
        }
        private int WriteAccess { get; set; }

        private void SetWriteAccess(string writeAccess)
        {
            try
            {
                int convertedValue = Convert.ToInt32(writeAccess);
                WriteAccess = convertedValue;
            }
            catch (Exception e)
            {
                WriteAccess = 0;
            }
        }
        private int MinValue { get; set; }

        private void SetMinValue(string minValue)
        {
            try
            {
                int convertedValue = Convert.ToInt32(minValue);
                MinValue = convertedValue;
            }
            catch (Exception e)
            {
                MinValue = 0;
            }
        }
        private int MaxValue { get; set; }

        private void SetMaxValue(string maxValue)
        {
            try
            {
                int convertedValue = Convert.ToInt32(maxValue);
                MaxValue = convertedValue;
            }
            catch (Exception e)
            {
                MaxValue = 0;
            }
        }
        private bool IsCounter { get; set; }

        private void SetIsCounter(string isCounter)
        {
            try
            {
                bool convertedValue = Convert.ToBoolean(isCounter);
                IsCounter = convertedValue;
            }
            catch (Exception e)
            {
                IsCounter = false;
            }
        }
        private bool UseAbsoluteValue { get; set; }

        private void SetUseAbsoluteValue(string useAbsoluteValue)
        {
            try
            {
                bool convertedValue = Convert.ToBoolean(useAbsoluteValue);
                UseAbsoluteValue = convertedValue;
            }
            catch (Exception e)
            {
                UseAbsoluteValue = false;
            }
        }
        private int CompressionAlgorithm { get; set; }

        private void SetCompressionAlgorithm(string compressionAlgorithm)
        {
            try
            {
                int convertedValue = Convert.ToInt32(compressionAlgorithm);
                CompressionAlgorithm = convertedValue;
            }
            catch (Exception e)
            {
                CompressionAlgorithm = 0;
            }
        }
        private int StaleDataDetectionInterval { get; set; }

        private void SetStaleDataDetectionInterval(string staleDataDetectionIntervalstaleDataDetectionInterval)
        {
            try
            {
                int convertedValue = Convert.ToInt32(staleDataDetectionIntervalstaleDataDetectionInterval);
                StaleDataDetectionInterval = convertedValue;
            }
            catch (Exception e)
            {
                StaleDataDetectionInterval = 0;
            }
        }

        private Signals()
        {
            _userAssignments = new List<UserAssignments>();
            _scriptSignals = new List<ScriptSignals>();
            _compressionSettings = new CompressionSettings();
        }

        public static List<Signals> GetSignalsList(Excel.Workbook dasWorkbook)
        {
            Excel.Worksheet localWorksheet = dasWorkbook.Worksheets[ExcelVariables.Signals.worksheetName] as Excel.Worksheet;
            List<Signals> signalsList = new List<Signals>();

            if (localWorksheet != null)
            {
                localWorksheet.Activate();
                int colCount = ExcelFunctions.LastColumnTotal(localWorksheet);
                int rowCount = ExcelFunctions.LastRowTotal(localWorksheet);

                for (int row = 1; row <= rowCount; row++)
                {
                    if (row > 1)
                    {
                        Signals signals = new Signals();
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

                                    if (header == ExcelVariables.Signals.active)
                                    {
                                        signals.SetActive(((Excel.Range)localWorksheet.Cells[row, column]).Value.ToString());
                                    }
                                    else if (header == ExcelVariables.Signals.alias)
                                    {
                                        signals.Alias = ((Excel.Range)localWorksheet.Cells[row, column]).Value.ToString();
                                    }
                                    else if (header == ExcelVariables.Signals.configuration)
                                    {
                                        signals.Configuration = ((Excel.Range)localWorksheet.Cells[row, column]).Value.ToString();
                                    }
                                    else if (header == ExcelVariables.Signals.counter)
                                    {
                                        signals.SetCounter(((Excel.Range)localWorksheet.Cells[row, column]).Value.ToString());
                                    }
                                    else if (header == ExcelVariables.Signals.deadband)
                                    {
                                        signals.SetDeadband(((Excel.Range)localWorksheet.Cells[row, column]).Value.ToString());
                                    }
                                    else if (header == ExcelVariables.Signals.description)
                                    {
                                        signals.Description = ((Excel.Range)localWorksheet.Cells[row, column]).Value
                                            .ToString();
                                    }
                                    else if (header == ExcelVariables.Signals.factor)
                                    {
                                        signals.SetFactor(((Excel.Range)localWorksheet.Cells[row, column]).Value.ToString());
                                    }
                                    else if (header == ExcelVariables.Signals.interpolate)
                                    {
                                        signals.SetInterpolate(((Excel.Range)localWorksheet.Cells[row, column]).Value.ToString());
                                    }
                                    else if (header == ExcelVariables.Signals.log)
                                    {
                                        signals.SetLog(((Excel.Range)localWorksheet.Cells[row, column]).Value.ToString());
                                    }
                                    else if (header == ExcelVariables.Signals.mode)
                                    {
                                        signals.SetMode(((Excel.Range)localWorksheet.Cells[row, column]).Value.ToString());
                                    }
                                    else if (header == ExcelVariables.Signals.name)
                                    {
                                        signals.Name = ((Excel.Range)localWorksheet.Cells[row, column]).Value
                                            .ToString();
                                    }
                                    else if (header == ExcelVariables.Signals.script)
                                    {
                                        signals.SetScript(((Excel.Range)localWorksheet.Cells[row, column]).Value.ToString());
                                    }
                                    else if (header == ExcelVariables.Signals.stream)
                                    {
                                        signals.SetStream(((Excel.Range)localWorksheet.Cells[row, column]).Value.ToString());
                                    }
                                    else if (header == ExcelVariables.Signals.type)
                                    {
                                        signals.Type = ((Excel.Range)localWorksheet.Cells[row, column]).Value
                                            .ToString();
                                    }
                                    else if (header == ExcelVariables.Signals.compressionAlgorithm)
                                    {
                                        signals.SetCompressionAlgorithm(((Excel.Range)localWorksheet.Cells[row, column]).Value.ToString());
                                    }
                                    else if (header == ExcelVariables.Signals.counterOverflow)
                                    {
                                        signals.SetCounterOverflow(((Excel.Range)localWorksheet.Cells[row, column]).Value.ToString());
                                    }
                                    else if (header == ExcelVariables.Signals.deviceName)
                                    {
                                        signals.DeviceName = ((Excel.Range)localWorksheet.Cells[row, column]).Value
                                            .ToString();
                                    }
                                    else if (header == ExcelVariables.Signals.gapInterval)
                                    {
                                        signals.SetGapInterval(((Excel.Range)localWorksheet.Cells[row, column]).Value.ToString());
                                    }
                                    else if (header == ExcelVariables.Signals.inactivityInterval)
                                    {
                                        signals.SetInactivityInterval(((Excel.Range)localWorksheet.Cells[row, column]).Value.ToString());
                                    }
                                    else if (header == ExcelVariables.Signals.isCounter)
                                    {
                                        signals.SetIsCounter(((Excel.Range)localWorksheet.Cells[row, column]).Value.ToString());
                                    }
                                    else if (header == ExcelVariables.Signals.maxValue)
                                    {
                                        signals.SetMaxValue(((Excel.Range)localWorksheet.Cells[row, column]).Value.ToString());
                                    }
                                    else if (header == ExcelVariables.Signals.minValue)
                                    {
                                        signals.SetMinValue(((Excel.Range)localWorksheet.Cells[row, column]).Value.ToString());
                                    }
                                    else if (header == ExcelVariables.Signals.plausibilityDelta)
                                    {
                                        signals.SetPlausibilityDelta(((Excel.Range)localWorksheet.Cells[row, column]).Value.ToString());
                                    }
                                    else if(header == ExcelVariables.Signals.readAccess)
                                    {
                                        signals.SetReadAccess(((Excel.Range)localWorksheet.Cells[row, column]).Value.ToString());
                                    }
                                    else if (header == ExcelVariables.Signals.timeDeadband)
                                    {
                                        signals.SetTimeDeadband(((Excel.Range)localWorksheet.Cells[row, column]).Value.ToString());
                                    }
                                    else if (header == ExcelVariables.Signals.writeAccess)
                                    {
                                        signals.SetWriteAccess(((Excel.Range)localWorksheet.Cells[row, column]).Value.ToString());
                                    }
                                    else if (header == ExcelVariables.Signals.conversionFactorFrom)
                                    {
                                        signals.SetConversionFactorFrom(((Excel.Range)localWorksheet.Cells[row, column]).Value.ToString());
                                    }
                                    else if (header == ExcelVariables.Signals.conversionFactorTo)
                                    {
                                        signals.SetConversionFactorTo(((Excel.Range)localWorksheet.Cells[row, column]).Value.ToString());
                                    }
                                    else if (header == ExcelVariables.Signals.useAbsoluteValue)
                                    {
                                        signals.SetUseAbsoluteValue(((Excel.Range)localWorksheet.Cells[row, column]).Value.ToString());
                                    }
                                    else if (header == ExcelVariables.Signals.staleDataDetectionInterval)
                                    {
                                        signals.SetStaleDataDetectionInterval(((Excel.Range)localWorksheet.Cells[row, column]).Value.ToString());
                                    }
                                    else if (header == ExcelVariables.Signals.deviation)
                                    {
                                        signals._compressionSettings.SetDeviation(((Excel.Range)localWorksheet.Cells[row, column]).Value.ToString());
                                    }
                                    else if (header == ExcelVariables.Signals.minimumTimeInterval)
                                    {
                                        signals._compressionSettings.SetMinimumTimeInterval(((Excel.Range)localWorksheet.Cells[row, column]).Value.ToString());
                                    }
                                    else if (header == ExcelVariables.Signals.maximumTimeInterval)
                                    {
                                        signals._compressionSettings.SetMaximumTimeInterval(
                                            ((Excel.Range)localWorksheet.Cells[row, column]).Value.ToString());
                                    }
                                    
                                }
                                catch (Exception e)
                                {
                                    Console.WriteLine(e);
                                    throw;
                                }
                            }
                        }

                        if (signals.IsFilled)
                        {
                            signalsList.Add(signals);
                        }
                    }
                }
            }
            
            return signalsList;
        }

        public static void AssignUserAssignmentsToSignals(List<Signals> signalsList,
            List<UserAssignments> userAssignmentsList)
        {
            Signals currentSignal = null;
            for (int i = 0; i < signalsList.Count; i++)
            {
                currentSignal = signalsList[i];
                for (int j = 0; j < userAssignmentsList.Count; j++)
                {
                    if (userAssignmentsList[j].EntityType == "Signals")
                    {
                        currentSignal._userAssignments.Add(JsonConverter.UserAssignments.CopyUserAssignment(userAssignmentsList[j]));
                    }
                }
                if (currentSignal._userAssignments.Count == 0)
                {
                    currentSignal._userAssignments = null;
                }
            }
        }

        public static void AssignScriptSignalsToSignals(List<Signals> signalsList,
            List<ScriptSignals> scriptSignalsList)
        {
            Signals currentSignal = null;
            for (int i = 0; i < signalsList.Count; i++)
            {
                currentSignal = signalsList[i];
                for (int j = 0; j < scriptSignalsList.Count; j++)
                {
                    currentSignal._scriptSignals.Add(JsonConverter.ScriptSignals.CopyScriptSignals(scriptSignalsList[j]));
                }

                if (currentSignal._scriptSignals.Count == 0)
                {
                    currentSignal._scriptSignals = null;
                }
            }
        }
    }
}