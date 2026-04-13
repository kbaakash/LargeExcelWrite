using System;
using LargeExcelWrite.Enumerations;

namespace LargeExcelWrite.Configuration
{
    public class ExportOptions
    {
        public string SheetNameTemplate { get; set; } = "Sheet{0}";
        public string FileNameTemplate { get; set; } = "Export_{0}.xlsx";
        //Used to generate sheet name dynamically
        public Func<int, string> SheetNameFactory { get; set; }
        //Used to generate file name dynamically
        public Func<int, string> FileNameFactory { get; set; }

        public bool AutoColumnWidth { get; set; } = true;
        public bool BoldHeader { get; set; } = true;
        public bool FreezeHeaderRow { get; set; } = true;

        public int MaxRowsPerSheet { get; set; } = 1_048_576;

        public SplitMode SplitMode { get; set; } =
            SplitMode.SingleFile_MultipleSheets;

        public IProgress<long> Progress { get; set; }
    }
}
