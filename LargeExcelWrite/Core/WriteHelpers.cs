using System;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Spreadsheet;

namespace LargeExcelWrite.Core
{
    public static class WriteHelpers
    {
        public static void WriteCell(OpenXmlWriter writer, object value)
        {
            if (value == null)
            {
                writer.WriteElement(new Cell());
                return;
            }

            if (value is int ||
                value is long ||
                value is double ||
                value is decimal ||
                value is float)
            {
                writer.WriteElement(new Cell
                {
                    DataType = CellValues.Number,
                    CellValue = new CellValue(Convert.ToString(value))
                });
            }
            else if (value is DateTime)
            {
                writer.WriteElement(new Cell
                {
                    DataType = CellValues.String,
                    CellValue = new CellValue(((DateTime)value)
                        .ToString("yyyy-MM-dd HH:mm:ss"))
                });
            }
            else if (value is bool)
            {
                writer.WriteElement(new Cell
                {
                    DataType = CellValues.Boolean,
                    CellValue = new CellValue((bool)value ? "1" : "0")
                });
            }
            else
            {
                writer.WriteElement(new Cell
                {
                    DataType = CellValues.String,
                    CellValue = new CellValue(value.ToString())
                });
            }
        }
    }

}
