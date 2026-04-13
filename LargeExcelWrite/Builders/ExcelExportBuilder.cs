using System.Collections.Generic;
using LargeExcelWrite.Configuration;
using LargeExcelWrite.Core;

namespace LargeExcelWrite.Builders
{
    public class ExcelExportBuilder<T>
    {
        private IEnumerable<T> _data;
        private List<ExcelColumnMap<T>> _columns;
        private ExportOptions _options = new ExportOptions();

        public ExcelExportBuilder<T> WithData(IEnumerable<T> data)
        {
            _data = data;
            return this;
        }

        public ExcelExportBuilder<T> WithColumns(List<ExcelColumnMap<T>> columns)
        {
            _columns = columns;
            return this;
        }

        public ExcelExportBuilder<T> WithOptions(ExportOptions options)
        {
            _options = options;
            return this;
        }

        public ExportResult Export(string filePath)
        {
            var exporter = new ExcelExporter();
            return exporter.Export(_data, _columns, filePath, _options);
        }
    }

}
