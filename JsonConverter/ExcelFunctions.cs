using System;
using Excel = Microsoft.Office.Interop.Excel;
using Newtonsoft.Json.Serialization;

namespace JsonConverter
{
    public class ExcelFunctions
    {
        public static int LastRowTotal(Excel.Worksheet wks)
        {
            Excel.Range lastCell = wks.Cells.SpecialCells(Excel.XlCellType.xlCellTypeLastCell, Type.Missing);
            return lastCell.Row;
        }

        public static int LastColumnTotal(Excel.Worksheet wks)
        {
            Excel.Range lastCell = wks.Cells.SpecialCells(Excel.XlCellType.xlCellTypeLastCell, Type.Missing);
            return lastCell.Column;
        }

        public DefaultContractResolver ContractResolver = new DefaultContractResolver()
        {
            NamingStrategy = new CamelCaseNamingStrategy()
        };

        
    }
}