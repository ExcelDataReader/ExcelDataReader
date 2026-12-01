using ExcelDataReader.Core;
using ExcelDataReader.Core.OpenXmlFormat;

namespace ExcelDataReader;

internal sealed class ExcelOpenXmlReader : ExcelDataReader<XlsxWorkbook, XlsxWorksheet>
{
    public ExcelOpenXmlReader(Stream stream, ExcelReaderConfiguration configuration)
    {
        var document = new ZipWorker(stream);
        Document = document;
        try
        {
            SetDocumentPropertiesLoader(document.LoadDocumentProperties);
            Workbook = new XlsxWorkbook(document, configuration);
            Workbook.SinglePassMode = configuration.SinglePassMode;
            SinglePassMode = configuration.SinglePassMode;

            // By default, the data reader is positioned on the first result.
            Reset();
        }
        catch (Exception exception)
        {
            ResourceCleanup.DisposeAll(exception, this, Document);
            throw;
        }
    }

    private ZipWorker? Document { get; set; }
}
