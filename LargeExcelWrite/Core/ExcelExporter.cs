using System.Collections.Generic;
using System.IO;
using System.Threading;
using System.Threading.Tasks;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using LargeExcelWrite.Abstractions;
using LargeExcelWrite.Configuration;
using LargeExcelWrite.Enumerations;

namespace LargeExcelWrite.Core
{
    internal class InternalExportState
    {
        public long TotalRows { get; set; }
        public int TotalSheets { get; set; }
        public int TotalFiles { get; set; }
    }

    public class ExcelExporter : IExcelExporter
    {
        public ExportResult Export<T>(
            IEnumerable<T> data,
            List<ExcelColumnMap<T>> columns,
            string filePath,
            ExportOptions options = null)
        {
            return ExportAsync(data, columns, filePath, options)
                .GetAwaiter()
                .GetResult();
        }
        public async Task<ExportResult> ExportAsync<T>(
            IEnumerable<T> data,
            List<ExcelColumnMap<T>> columns,
            string baseFilePath,
            ExportOptions options = null,
            CancellationToken cancellationToken = default)
        {
            options = options ?? new ExportOptions();

            var stopwatch = System.Diagnostics.Stopwatch.StartNew();

            InternalExportState state;

            if (options.SplitMode == SplitMode.SingleFile_MultipleSheets)
            {
                state = await ExportSingleFileMultiSheet(
                    data, columns, baseFilePath,
                    options, cancellationToken);
            }
            else
            {
                state = await ExportMultipleFiles(
                    data, columns, baseFilePath,
                    options, cancellationToken);
            }

            stopwatch.Stop();

            return new ExportResult
            {
                TotalRows = state.TotalRows,
                TotalSheets = state.TotalSheets,
                Duration = stopwatch.Elapsed
            };
        }
        private async Task<InternalExportState> ExportSingleFileMultiSheet<T>(
            IEnumerable<T> data,
            List<ExcelColumnMap<T>> columns,
            string filePath,
            ExportOptions options,
            CancellationToken cancellationToken)
        {
            var state = new InternalExportState();

            int maxRowsPerSheet = options.MaxRowsPerSheet;
            var progress = options.Progress;
            var sheetNameFactory = options.SheetNameFactory;
            string sheetNameTemplate = options.SheetNameTemplate;

            using (var document =
                SpreadsheetDocument.Create(filePath, SpreadsheetDocumentType.Workbook))
            {
                var workbookPart = document.AddWorkbookPart();
                workbookPart.Workbook = new Workbook();
                var sheets = workbookPart.Workbook.AppendChild(new Sheets());

                int sheetIndex = 1;
                int rowCount = 0;

                WorksheetPart worksheetPart = null;
                OpenXmlWriter writer = null;

                void CreateSheet()
                {
                    worksheetPart = workbookPart.AddNewPart<WorksheetPart>();
                    writer = OpenXmlWriter.Create(worksheetPart);

                    writer.WriteStartElement(new Worksheet());
                    writer.WriteStartElement(new SheetData());

                    string sheetName = sheetNameFactory != null
                        ? sheetNameFactory(sheetIndex)
                        : sheetNameTemplate + sheetIndex;

                    sheets.Append(new Sheet
                    {
                        Id = workbookPart.GetIdOfPart(worksheetPart),
                        SheetId = (uint)sheetIndex,
                        Name = sheetName
                    });

                    sheetIndex++;
                    state.TotalSheets++;
                    rowCount = 0;

                    WriteHeader(writer, columns);
                    rowCount++;
                }

                CreateSheet();

                foreach (var item in data)
                {
                    cancellationToken.ThrowIfCancellationRequested();

                    if (rowCount >= maxRowsPerSheet)
                    {
                        writer.WriteEndElement();
                        writer.WriteEndElement();
                        writer.Close();
                        CreateSheet();
                    }

                    writer.WriteStartElement(new Row());

                    int colCount = columns.Count;
                    for (int i = 0; i < colCount; i++)
                    {
                        var selector = columns[i].Selector;
                        WriteHelpers.WriteCell(writer, selector(item));
                    }

                    writer.WriteEndElement();

                    state.TotalRows++;
                    rowCount++;

                    progress?.Report(state.TotalRows);

                    if ((state.TotalRows & 8191) == 0) // faster than % 10000
                        await Task.Yield();
                }

                writer.WriteEndElement();
                writer.WriteEndElement();
                writer.Close();

                workbookPart.Workbook.Save();
            }

            return state;
        }

        private async Task<InternalExportState> ExportMultipleFiles<T>(
            IEnumerable<T> data,
            List<ExcelColumnMap<T>> columns,
            string baseFilePath,
            ExportOptions options,
            CancellationToken cancellationToken)
        {
            var state = new InternalExportState();

            int maxRowsPerSheet = options.MaxRowsPerSheet;
            var progress = options.Progress;
            var fileNameFactory = options.FileNameFactory;
            string fileNameTemplate = options.FileNameTemplate;

            int fileIndex = 1;

            using (var enumerator = data.GetEnumerator())
            {
                while (true)
                {
                    int rowCount = 0;

                    string fileName = fileNameFactory != null
                        ? fileNameFactory(fileIndex)
                        : fileNameTemplate + fileIndex;

                    using (var document =
                        SpreadsheetDocument.Create(fileName, SpreadsheetDocumentType.Workbook))
                    {
                        var workbookPart = document.AddWorkbookPart();
                        workbookPart.Workbook = new Workbook();
                        var sheets = workbookPart.Workbook.AppendChild(new Sheets());

                        var worksheetPart = workbookPart.AddNewPart<WorksheetPart>();
                        var writer = OpenXmlWriter.Create(worksheetPart);

                        writer.WriteStartElement(new Worksheet());
                        writer.WriteStartElement(new SheetData());

                        sheets.Append(new Sheet
                        {
                            Id = workbookPart.GetIdOfPart(worksheetPart),
                            SheetId = 1,
                            Name = "Sheet1"
                        });

                        WriteHeader(writer, columns);
                        rowCount++;

                        int colCount = columns.Count;

                        while (rowCount < maxRowsPerSheet && enumerator.MoveNext())
                        {
                            cancellationToken.ThrowIfCancellationRequested();

                            writer.WriteStartElement(new Row());

                            var current = enumerator.Current;

                            for (int i = 0; i < colCount; i++)
                            {
                                var selector = columns[i].Selector;
                                WriteHelpers.WriteCell(writer, selector(current));
                            }

                            writer.WriteEndElement();

                            state.TotalRows++;
                            rowCount++;

                            progress?.Report(state.TotalRows);
                        }

                        writer.WriteEndElement();
                        writer.WriteEndElement();
                        writer.Close();

                        workbookPart.Workbook.Save();
                    }

                    state.TotalFiles++;
                    fileIndex++;

                    if (rowCount < maxRowsPerSheet)
                        break;

                    await Task.Yield();
                }
            }

            return state;
        }


        public async Task<MemoryStream> ExportToStreamAsync<T>(
            IEnumerable<T> data,
            List<ExcelColumnMap<T>> columns,
            ExportOptions options = null,
            CancellationToken cancellationToken = default)
        {
            options = options ?? new ExportOptions();

            if (options.SplitMode == SplitMode.MultipleFiles)
                throw new System.InvalidOperationException(
                    "MemoryStream export does not support MultipleFiles split mode.");

            var state = new InternalExportState();

            var stream = new MemoryStream();

            using (SpreadsheetDocument document =
                SpreadsheetDocument.Create(stream, SpreadsheetDocumentType.Workbook, true))
            {
                await WriteSingleWorkbookToDocument(
                    document, data, columns, options, cancellationToken, state);
            }

            stream.Position = 0;
            return stream;
        }
        private async Task WriteSingleWorkbookToDocument<T>(
            SpreadsheetDocument document,
            IEnumerable<T> data,
            List<ExcelColumnMap<T>> columns,
            ExportOptions options,
            CancellationToken cancellationToken,
            InternalExportState state)
        {
            WorkbookPart workbookPart = document.AddWorkbookPart();
            workbookPart.Workbook = new Workbook();
            Sheets sheets = workbookPart.Workbook.AppendChild(new Sheets());

            int sheetIndex = 1;
            int rowCount = 0;

            WorksheetPart worksheetPart = null;
            OpenXmlWriter writer = null;

            void CreateSheet()
            {
                worksheetPart = workbookPart.AddNewPart<WorksheetPart>();
                writer = OpenXmlWriter.Create(worksheetPart);

                writer.WriteStartElement(new Worksheet());
                writer.WriteStartElement(new SheetData());

                sheets.Append(new Sheet()
                {
                    Id = workbookPart.GetIdOfPart(worksheetPart),
                    SheetId = (uint)sheetIndex,
                    Name = options.SheetNameFactory != null
                        ? options.SheetNameFactory(sheetIndex)
                        : string.Format(options.SheetNameTemplate, sheetIndex)
                });

                sheetIndex++;
                state.TotalSheets++;
                rowCount = 0;

                WriteHeader(writer, columns);
                rowCount++;
            }

            CreateSheet();

            foreach (var item in data)
            {
                cancellationToken.ThrowIfCancellationRequested();

                if (rowCount >= options.MaxRowsPerSheet)
                {
                    writer.WriteEndElement();
                    writer.WriteEndElement();
                    writer.Close();
                    CreateSheet();
                }

                writer.WriteStartElement(new Row());

                foreach (var col in columns)
                    WriteHelpers.WriteCell(writer, col.Selector(item));

                writer.WriteEndElement();

                state.TotalRows++;
                rowCount++;

                options.Progress?.Report(state.TotalRows);

                if (state.TotalRows % 10000 == 0)
                    await Task.Yield();
            }

            writer.WriteEndElement();
            writer.WriteEndElement();
            writer.Close();

            workbookPart.Workbook.Save();
        }

        private void WriteHeader<T>(
            OpenXmlWriter writer,
            List<ExcelColumnMap<T>> columns)
        {
            writer.WriteStartElement(new Row());

            foreach (var col in columns)
                WriteHelpers.WriteCell(writer, col.Header);

            writer.WriteEndElement();
        }
    }
}
