using System;
using System.Reflection.Emit;
using Excel = Microsoft.Office.Interop.Excel;
using Newtonsoft.Json;


namespace JsonConverter
{
    public class CompressionSettings
    {
        
        public int Deviation { get; set; }

        public void SetDeviation(string deviation)
        {
            try
            {
                int convertedValue = Convert.ToInt32(deviation);
                Deviation = convertedValue;
            }
            catch (Exception e)
            {
                Deviation = 0;
            }
        }
        public int MinimumTimeInterval { get; set; }

        public void SetMinimumTimeInterval(string minimumTimeInterval)
        {
            try
            {
                int convertedValue = Convert.ToInt32(minimumTimeInterval);
                MinimumTimeInterval = convertedValue;
            }
            catch (Exception e)
            {
                MinimumTimeInterval = 0;
            }
        }
        public int MaximumTimeInterval { get; set; }

        public void SetMaximumTimeInterval(string maximumTimeInterval)
        {
            try
            {
                int convertedValue = Convert.ToInt32(maximumTimeInterval);
                MaximumTimeInterval = convertedValue;
            }
            catch (Exception e)
            {
                MaximumTimeInterval = 0;
            }
        }

        
    }
}