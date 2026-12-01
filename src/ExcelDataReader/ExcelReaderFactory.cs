using System.Diagnostics.CodeAnalysis;
using ExcelDataReader.Core;
using ExcelDataReader.Core.BinaryFormat;
using ExcelDataReader.Core.CompoundFormat;
using ExcelDataReader.Core.OfficeCrypto;
using ExcelDataReader.Core.XmlSpreadsheetFormat;
using ExcelDataReader.Exceptions;

namespace ExcelDataReader;

/// <summary>
/// The ExcelReader Factory.
/// </summary>
/// <remarks>
/// Input errors may also occur when reading worksheets or requesting lazily loaded metadata.
/// Documented exceptions are not exhaustive; malformed content may also cause standard .NET exceptions.
/// </remarks>
public static class ExcelReaderFactory
{
    private const string DirectoryEntryWorkbook = "Workbook";
    private const string DirectoryEntryBook = "Book";
    private const string DirectoryEntryEncryptedPackage = "EncryptedPackage";
    private const string DirectoryEntryEncryptionInfo = "EncryptionInfo";

    private enum FileProbe
    {
        Unknown,
        Compound,
        Biff,
        Zip,
    }

    /// <summary>
    /// Creates an instance of <see cref="ExcelBinaryReader"/> or <see cref="ExcelOpenXmlReader"/>.
    /// </summary>
    /// <param name="fileStream">The file stream.</param>
    /// <param name="configuration">The configuration object.</param>
    /// <returns>The excel data reader.</returns>
    /// <exception cref="HeaderException">The input header is not recognized.</exception>
    /// <exception cref="InvalidPasswordException">The workbook password is required but missing or incorrect.</exception>
    /// <exception cref="ExcelReaderException">A recognized workbook structure is invalid or a required workbook part is missing.</exception>
    public static IExcelDataReader CreateReader(Stream fileStream, ExcelReaderConfiguration? configuration = null)
    {
        configuration ??= new ExcelReaderConfiguration();
        fileStream = PrepareInputStream(fileStream, configuration);

        var probe = ProbeFile(fileStream);

        if (probe == FileProbe.Compound)
        {
            // Can be BIFF5-8 or password protected OpenXml
            var document = new CompoundDocument(fileStream);
            if (TryGetWorkbook(fileStream, document, out var stream))
            {
                return CreateCompoundBinaryReader(stream, configuration, document, fileStream);
            }

            if (TryGetEncryptedPackage(fileStream, document, configuration.Password, out stream))
            {
                return new ExcelOpenXmlReader(stream, configuration);
            }

            throw new ExcelReaderException(Errors.ErrorStreamWorkbookNotFound);
        }

        if (probe == FileProbe.Biff)
        {
            return new ExcelBinaryReader(fileStream, configuration);
        }

        if (probe == FileProbe.Zip)
        {
            // zip files start with 'PK'
            return new ExcelOpenXmlReader(fileStream, configuration);
        }

        if (SpreadsheetXmlWorkbook.IsSpreadsheetXmlStream(fileStream))
        {
            return new ExcelSpreadsheetXmlReader(fileStream, configuration.SinglePassMode);
        }

        throw new HeaderException(Errors.ErrorHeaderSignature);
    }

    /// <summary>
    /// Creates an instance of <see cref="ExcelBinaryReader"/>.
    /// </summary>
    /// <param name="fileStream">The file stream.</param>
    /// <param name="configuration">The configuration object.</param>
    /// <returns>The excel data reader.</returns>
    /// <exception cref="HeaderException">The input header is not recognized.</exception>
    /// <exception cref="InvalidPasswordException">The workbook password is required but missing or incorrect.</exception>
    /// <exception cref="ExcelReaderException">A recognized workbook structure is invalid or a required workbook part is missing.</exception>
    public static IExcelDataReader CreateBinaryReader(Stream fileStream, ExcelReaderConfiguration? configuration = null)
    {
        configuration ??= new ExcelReaderConfiguration();
        fileStream = PrepareInputStream(fileStream, configuration);

        var probe = ProbeFile(fileStream);

        if (probe == FileProbe.Compound)
        {
            var document = new CompoundDocument(fileStream);
            if (TryGetWorkbook(fileStream, document, out var stream))
            {
                return CreateCompoundBinaryReader(stream, configuration, document, fileStream);
            }
            else
            {
                throw new ExcelReaderException(Errors.ErrorStreamWorkbookNotFound);
            }
        }
        else if (probe == FileProbe.Biff)
        {
            return new ExcelBinaryReader(fileStream, configuration);
        }
        else
        {
            throw new HeaderException(Errors.ErrorHeaderSignature);
        }
    }

    /// <summary>
    /// Creates an instance of <see cref="ExcelOpenXmlReader"/>.
    /// </summary>
    /// <param name="fileStream">The file stream.</param>
    /// <param name="configuration">The reader configuration -or- <see langword="null"/> to use the default configuration.</param>
    /// <returns>The excel data reader.</returns>
    /// <exception cref="HeaderException">The input header is not recognized.</exception>
    /// <exception cref="InvalidPasswordException">The workbook password is required but missing or incorrect.</exception>
    /// <exception cref="ExcelReaderException">A recognized workbook structure is invalid or a required workbook part is missing.</exception>
    public static IExcelDataReader CreateOpenXmlReader(Stream fileStream, ExcelReaderConfiguration? configuration = null)
    {
        configuration ??= new ExcelReaderConfiguration();
        fileStream = PrepareInputStream(fileStream, configuration);

        var probe = ProbeFile(fileStream);

        // Probe for password protected compound document or zip file
        if (probe == FileProbe.Compound)
        {
            var document = new CompoundDocument(fileStream);
            if (TryGetEncryptedPackage(fileStream, document, configuration.Password, out var stream))
            {
                return new ExcelOpenXmlReader(stream, configuration);
            }

            throw new ExcelReaderException(Errors.ErrorCompoundNoOpenXml);
        }

        if (probe == FileProbe.Zip)
        {
            // Zip files start with 'PK'
            return new ExcelOpenXmlReader(fileStream, configuration);
        }

        throw new HeaderException(Errors.ErrorHeaderSignature);
    }

    /// <summary>
    /// Creates an instance of ExcelCsvReader.
    /// </summary>
    /// <param name="fileStream">The file stream.</param>
    /// <param name="configuration">The reader configuration -or- <see langword="null"/> to use the default configuration.</param>
    /// <returns>The excel data reader.</returns>
    /// <exception cref="ArgumentException">
    /// A separator candidate is null or empty, or a multi-character candidate contains CR, LF, or the configured quote character.
    /// </exception>
    public static IExcelDataReader CreateCsvReader(Stream fileStream, ExcelReaderConfiguration? configuration = null)
    {
        configuration ??= new ExcelReaderConfiguration();
        fileStream = PrepareInputStream(fileStream, configuration);

        return new ExcelCsvReader(fileStream, () => configuration.FallbackEncoding, configuration.AutodetectSeparators, configuration.AnalyzeInitialCsvRows, configuration.QuoteChar, configuration.TrimWhiteSpace, configuration.EscapeChar);
    }

    private static FileProbe ProbeFile(Stream stream)
    {
#if NETSTANDARD2_1_OR_GREATER || NET8_0_OR_GREATER
        Span<byte> probe = stackalloc byte[8];
        probe.Clear();
#else
        var probe = new byte[8];
#endif
        stream.Seek(0, SeekOrigin.Begin);
#if NETSTANDARD2_1_OR_GREATER || NET8_0_OR_GREATER
        stream.ReadAtLeast(probe, probe.Length, throwOnEndOfStream: false);
#else
        stream.ReadAtLeast(probe, 0, probe.Length, probe.Length, throwOnEndOfStream: false);
#endif
        stream.Seek(0, SeekOrigin.Begin);

        if (CompoundDocument.IsCompoundDocument(probe))
            return FileProbe.Compound;
        if (XlsWorkbook.IsRawBiffStream(probe))
            return FileProbe.Biff;
        return probe[0] == 0x50 && probe[1] == 0x4B ? FileProbe.Zip : FileProbe.Unknown;
    }

    private static bool TryGetWorkbook(Stream fileStream, CompoundDocument document, [NotNullWhen(true)] out Stream? stream)
    {
        var workbookEntry = document.FindEntry(DirectoryEntryWorkbook, DirectoryEntryBook);
        if (workbookEntry != null)
        {
            if (workbookEntry.EntryType != STGTY.STGTY_STREAM)
            {
                throw new ExcelReaderException(Errors.ErrorWorkbookIsNotStream);
            }

            stream = new CompoundStream(document, fileStream, workbookEntry.StreamFirstSector, workbookEntry.GetSupportedStreamSize(), workbookEntry.IsEntryMiniStream, false);
            return true;
        }

        stream = null;
        return false;
    }

    private static ExcelBinaryReader CreateCompoundBinaryReader(Stream stream, ExcelReaderConfiguration configuration, CompoundDocument document, Stream fileStream)
    {
        try
        {
            return new ExcelBinaryReader(stream, configuration, () => CompoundDocumentPropertiesReader.Load(document, fileStream));
        }
        catch (Exception error)
        {
            Core.ResourceCleanup.DisposeAll(error, stream);
            throw;
        }
    }

    private static bool TryGetEncryptedPackage(Stream fileStream, CompoundDocument document, string? password, [NotNullWhen(true)] out Stream? stream)
    {
        var encryptedPackage = document.FindEntry(DirectoryEntryEncryptedPackage);
        var encryptionInfo = document.FindEntry(DirectoryEntryEncryptionInfo);

        if (encryptedPackage == null || encryptionInfo == null)
        {
            stream = null;
            return false;
        }

        var infoBytes = document.ReadStream(fileStream, encryptionInfo.StreamFirstSector, encryptionInfo.GetSupportedStreamSize(), encryptionInfo.IsEntryMiniStream);
        var encryption = EncryptionInfo.Create(infoBytes);

        // The magic password used for write-protected workbooks takes precedence.
        if (!encryption.TryVerifyPassword("VelvetSweatshop", out var secretKey) &&
            (password == null || !encryption.TryVerifyPassword(password, out secretKey)))
        {
            throw new InvalidPasswordException(Errors.ErrorInvalidPassword);
        }

        var packageStream = new CompoundStream(document, fileStream, encryptedPackage.StreamFirstSector, encryptedPackage.GetSupportedStreamSize(), encryptedPackage.IsEntryMiniStream, false);

        stream = encryption.CreateEncryptedPackageStream(packageStream, secretKey);
        return true;
    }

    private static Stream GetSeekableStream(Stream fileStream)
    {
        if (fileStream.CanSeek)
            return fileStream;

        using (fileStream)
        {
            // LeaveOpen semantics are handled by wrapping the caller stream before this call.
            var seekableStream = new MemoryStream();
            fileStream.CopyTo(seekableStream);
            seekableStream.Seek(0, SeekOrigin.Begin);
            return seekableStream;
        }
    }

    private static Stream PrepareInputStream(Stream fileStream, ExcelReaderConfiguration configuration)
    {
        ArgumentNullException.ThrowIfNull(fileStream);

        if (configuration.LeaveOpen)
        {
            fileStream = new LeaveOpenStream(fileStream);
        }

        return GetSeekableStream(fileStream);
    }
}