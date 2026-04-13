using System.Collections.Generic;
using System.IO;
using System.Threading;
using System.Threading.Tasks;
using LargeExcelWrite.Configuration;

namespace LargeExcelWrite.Abstractions
{
    public interface IExcelExporter
    {
        ExportResult Export<T>(
            IEnumerable<T> data,
            List<ExcelColumnMap<T>> columns,
            string filePath,
            ExportOptions options = null);

        Task<ExportResult> ExportAsync<T>(
            IEnumerable<T> data,
            List<ExcelColumnMap<T>> columns,
            string baseFilePath,
            ExportOptions options = null,
            CancellationToken cancellationToken = default);

        Task<MemoryStream> ExportToStreamAsync<T>(
            IEnumerable<T> data,
            List<ExcelColumnMap<T>> columns,
            ExportOptions options = null,
            CancellationToken cancellationToken = default);

    }

}
