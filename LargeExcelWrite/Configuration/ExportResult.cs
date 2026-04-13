using System;

namespace LargeExcelWrite.Configuration
{
    public class ExportResult
    {
        public long TotalRows { get; set; }
        public int TotalSheets { get; set; }
        public TimeSpan Duration { get; set; }
        public double RowsPerSecond =>
            Duration.TotalSeconds > 0
                ? TotalRows / Duration.TotalSeconds
                : 0;
    }

}
