using System;
using System.Collections.Generic;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;

namespace LargeExcelWrite
{
    /// <summary>
    /// Provides functionality to export a collection of records to an Excel file using the Open XML SDK.
    /// </summary>
    /// <remarks>This class is intended for exporting large datasets to Excel files (.xlsx) efficiently by
    /// writing data directly to the file stream. It supports splitting data across multiple sheets if the number of
    /// records exceeds the maximum allowed rows per sheet in Excel. The class is static and cannot be
    /// instantiated.</remarks>
    public static class ExcelExporter_old
    {
        /// <summary>
        /// Exports a collection of records to an Excel file using the specified column mappings.
        /// </summary>
        /// <remarks>If the number of records exceeds the maximum number of rows per Excel sheet
        /// (1,048,576), additional sheets are created automatically. The method writes column headers as the first row
        /// in each sheet. The output file is created in the Office Open XML format (.xlsx).</remarks>
        /// <typeparam name="T">The type of the records to export.</typeparam>
        /// <param name="records">The collection of records to be exported to the Excel file. Each record represents a row in the output.</param>
        /// <param name="columns">A list of column mappings that define how each property of the record type is mapped to a column in the
        /// Excel file. Each mapping specifies the column header and a selector for the property value.</param>
        /// <param name="filePath">The full file path where the Excel file will be created. If a file already exists at this path, it will be
        /// overwritten.</param>
        public static void ExportToExcel<T>(IEnumerable<T> records, List<ExcelColumnMap<T>> columns, string filePath)
        {
            const int maxRowsPerSheet = 1_048_576;

            using (SpreadsheetDocument document =
                SpreadsheetDocument.Create(filePath, SpreadsheetDocumentType.Workbook))
            {
                WorkbookPart workbookPart = document.AddWorkbookPart();
                workbookPart.Workbook = new Workbook();
                Sheets sheets = workbookPart.Workbook.AppendChild(new Sheets());

                int sheetIndex = 1;
                int rowCountInSheet = 0;
                int totalWritten = 0;

                WorksheetPart worksheetPart = null;
                OpenXmlWriter writer = null;

                void CreateNewSheet()
                {
                    worksheetPart = workbookPart.AddNewPart<WorksheetPart>();
                    writer = OpenXmlWriter.Create(worksheetPart);

                    writer.WriteStartElement(new Worksheet());
                    writer.WriteStartElement(new SheetData());

                    sheets.Append(new Sheet()
                    {
                        Id = workbookPart.GetIdOfPart(worksheetPart),
                        SheetId = (uint)sheetIndex,
                        Name = "Sheet" + sheetIndex
                    });

                    sheetIndex++;
                    rowCountInSheet = 0;

                    // Write Header Row
                    writer.WriteStartElement(new Row());

                    foreach (var col in columns)
                        WriteCell(writer, col.Header);

                    writer.WriteEndElement();

                    rowCountInSheet++;
                }

                CreateNewSheet();

                foreach (var record in records)
                {
                    if (rowCountInSheet >= maxRowsPerSheet)
                    {
                        writer.WriteEndElement();
                        writer.WriteEndElement();
                        writer.Close();

                        CreateNewSheet();
                    }

                    writer.WriteStartElement(new Row());

                    foreach (var col in columns)
                    {
                        var value = col.Selector(record);
                        WriteCell(writer, value);
                    }

                    writer.WriteEndElement();

                    rowCountInSheet++;
                    totalWritten++;

                    if (totalWritten % 500000 == 0)
                        Console.WriteLine($"Written {totalWritten} rows...");
                }

                writer.WriteEndElement();
                writer.WriteEndElement();
                writer.Close();

                workbookPart.Workbook.Save();
            }

            Console.WriteLine("Export completed successfully.");
        }
        /// <summary>
        /// Writes a cell element to the specified OpenXmlWriter using the provided value, inferring the cell data type
        /// as number or string.
        /// </summary>
        /// <remarks>The method determines the cell's data type based on the runtime type of the value.
        /// Supported numeric types are written as number cells; all other types are written as string cells. The caller
        /// is responsible for ensuring the writer is positioned correctly within the document structure.</remarks>
        /// <param name="writer">The OpenXmlWriter to which the cell element will be written. Must not be null.</param>
        /// <param name="value">The value to write into the cell. Numeric types are written as number cells; all other types are written as
        /// string cells. If null, an empty cell is written.</param>
        static void WriteCell(OpenXmlWriter writer, object value)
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
