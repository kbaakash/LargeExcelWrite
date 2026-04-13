using System;
using System.Collections.Generic;
using System.Threading.Tasks;
using LargeExcelWrite.Builders;
using LargeExcelWrite.Configuration;
using LargeExcelWrite.Enumerations;
using Microsoft.Build.Utilities;

namespace LargeExcelWrite
{
    internal class Program
    {
        static void Main(string[] args)
        {
            //[httpget("export")]
            //public async Task<IActionresult> export()
            //{
            //    var stream = await _excelexporter.exporttostreamasync(
            //        generaterecords(1000000),
            //        columns,
            //        new exportoptions());

            //    return file(stream,
            //        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            //        "export.xlsx");
            //}

            //var result = new excelexportbuilder<myrecord>()
            //.withdata(generaterecords(4_000_000))
            //.withcolumns(columns)
            //.withoptions(new exportoptions
            //{
            //    sheetnametemplate = "orders_{0}"
            //})
            //.export("output.xlsx");

            //console.writeline("rows/sec: " + result.rowspersecond);

            //Exporting dat into a single file
            var options1 = new ExportOptions
            {
                SplitMode = SplitMode.SingleFile_MultipleSheets,
                SheetNameTemplate = "Orders_{0}"
            };

            //One file with multiple sheets with max 1M per sheet
            var options2 = new ExportOptions
            {
                SplitMode = SplitMode.MultipleFiles,
                FileNameFactory = index => $"Orders_{DateTime.Now:yyyyMMdd}_Part_{index}.xlsx",
                MaxRowsPerSheet = 1_000_000
            };

            var batchId = Guid.NewGuid().ToString().Substring(0, 8);

            //Multiple files with a single sheet max row per sheete 1M
            var options3 = new ExportOptions
            {
                SplitMode = SplitMode.MultipleFiles,
                FileNameFactory = index =>
                    $"Batch_{batchId}_File_{index}_{DateTime.Now:HHmmss}.xlsx"
            };

            Console.WriteLine($"Start exporting at {DateTime.Now:HH:mm:ss}");

            //var records = GenerateRecords(4_000_000);
            var records = GenerateRecords(1_000);

            var columns = new List<ExcelColumnMap<MyRecord>>
            {
                new ExcelColumnMap<MyRecord>("Column 1 Custom", x => x.Col1),
                new ExcelColumnMap<MyRecord>("Column 2", x => x.Col2),
                new ExcelColumnMap<MyRecord>("Column 3", x => x.Col3),
                new ExcelColumnMap<MyRecord>("Column 4", x => x.Col4),
                new ExcelColumnMap<MyRecord>("Column 5 First", x => x.Col5),
                new ExcelColumnMap<MyRecord>("Column 6", x => x.Col6),
                new ExcelColumnMap<MyRecord>("Column 7", x => x.Col7),
                new ExcelColumnMap<MyRecord>("Column 8", x => x.Col8),
                new ExcelColumnMap<MyRecord>("Column 9", x => x.Col9),
                new ExcelColumnMap<MyRecord>("Column 10", x => x.Col10),
                new ExcelColumnMap<MyRecord>("Column 11", x => x.Col11),
                new ExcelColumnMap<MyRecord>("Column 12", x => x.Col12),
                new ExcelColumnMap<MyRecord>("Column 13", x => x.Col13),
                new ExcelColumnMap<MyRecord>("Column 14", x => x.Col14),
                new ExcelColumnMap<MyRecord>("Column 15", x => x.Col15),
                new ExcelColumnMap<MyRecord>("Column 16", x => x.Col16),
                new ExcelColumnMap<MyRecord>("Column 17", x => x.Col17),
                new ExcelColumnMap<MyRecord>("Column 18", x => x.Col18),
                new ExcelColumnMap<MyRecord>("Column 19", x => x.Col19),
                new ExcelColumnMap<MyRecord>("Column 20", x => x.Col20),
                new ExcelColumnMap<MyRecord>("Column 21", x => x.Col21),
                new ExcelColumnMap<MyRecord>("Column 22", x => x.Col22),
                new ExcelColumnMap<MyRecord>("Column 23", x => x.Col23),
                new ExcelColumnMap<MyRecord>("Column 24", x => x.Col24),
                new ExcelColumnMap<MyRecord>("Column 25", x => x.Col25),
                new ExcelColumnMap<MyRecord>("Column 26", x => x.Col26)
            };

            ExcelExporter_old.ExportToExcel(records, columns, "LargeData.xlsx");

            Console.WriteLine($"Stopped exporting at {DateTime.Now:HH:mm:ss}");
        }

        /// <summary>
        /// Generates a collection of MyRecord instances with the specified count.
        /// </summary>
        /// <param name="count">The number of records to generate.</param>
        /// <returns>An enumerable collection of MyRecord instances.</returns>
        static IEnumerable<MyRecord> GenerateRecords(int count)
        {
            for (int i = 1; i <= count; i++)
            {
                if (i % 500000 == 0)
                    Console.WriteLine($"Generated {i} records...");

                yield return new MyRecord
                {
                    Col1 = $"R{i}C1",
                    Col2 = $"R{i}C2",
                    Col3 = $"R{i}C3",
                    Col4 = $"R{i}C4",
                    Col5 = $"R{i}C5",
                    Col6 = $"R{i}C6",
                    Col7 = $"R{i}C7",
                    Col8 = $"R{i}C8",
                    Col9 = $"R{i}C9",
                    Col10 = $"R{i}C10",
                    Col11 = $"R{i}C11",
                    Col12 = $"R{i}C12",
                    Col13 = $"R{i}C13",
                    Col14 = $"R{i}C14",
                    Col15 = $"R{i}C15",
                    Col16 = $"R{i}C16",
                    Col17 = $"R{i}C17",
                    Col18 = $"R{i}C18",
                    Col19 = $"R{i}C19",
                    Col20 = $"R{i}C20",
                    Col21 = $"R{i}C21",
                    Col22 = $"R{i}C22",
                    Col23 = $"R{i}C23",
                    Col24 = $"R{i}C24",
                    Col25 = $"R{i}C25",
                    Col26 = $"R{i}C26"
                };
            }
        }

    }
}
