using System;

namespace LargeExcelWrite.Configuration
{
    public class ExcelColumnMap<T>
    {
        public string Header { get; set; }
        public Func<T, object> Selector { get; set; }
        public double? Width { get; set; }

        public ExcelColumnMap(string header, Func<T, object> selector)
        {
            Header = header;
            Selector = selector;
        }
    }

}
