using System.Security.Cryptography;

namespace ExcelDataReader.Core.OfficeCrypto;

internal sealed class StandardEncryptedPackageStream : Stream
{
    public StandardEncryptedPackageStream(Stream underlyingStream, byte[] secretKey, StandardEncryption encryption)
    {
#if NETSTANDARD2_1_OR_GREATER || NET8_0_OR_GREATER
        Span<byte> header = stackalloc byte[8];
        int bytesRead = underlyingStream.ReadAtLeast(header, header.Length, throwOnEndOfStream: false);
#else
        var header = new byte[8];
        int bytesRead = underlyingStream.ReadAtLeast(header, 0, header.Length, header.Length, throwOnEndOfStream: false);
#endif
        if (bytesRead != header.Length)
            throw new EndOfStreamException("Incomplete encrypted package header.");

#if NETSTANDARD2_1_OR_GREATER || NET8_0_OR_GREATER
        ulong length = BitConverter.ToUInt64(header);
#else
        ulong length = BitConverter.ToUInt64(header, 0);
#endif
        if (length > long.MaxValue)
            throw new CryptographicException("Invalid encrypted package length.");
        DecryptedLength = (long)length;

        Cipher = CryptoHelpers.CreateCipher(encryption.CipherAlgorithm, encryption.KeySize, encryption.BlockSize, CipherMode.ECB);
        Decryptor = Cipher.CreateDecryptor(secretKey, encryption.SaltValue);

        // Wrap CryptoStream to override the length and dispose the cipher and transform 
        // Zip readers scan backwards from the end for the central zip directory, and could fail if its too far away
        // CryptoStream is forward-only, so assume the zip readers read everything to memory
        BaseStream = new CryptoStream(underlyingStream, Decryptor, CryptoStreamMode.Read);
    }

    public override bool CanRead => GetBaseStream().CanRead;

    public override bool CanSeek => GetBaseStream().CanSeek;

    public override bool CanWrite => GetBaseStream().CanWrite;

    public override long Length => DecryptedLength;

    public override long Position
    {
        get => GetBaseStream().Position;
        set => GetBaseStream().Position = value;
    }

    private CryptoStream? BaseStream { get; set; }

    private SymmetricAlgorithm? Cipher { get; set; }

    private ICryptoTransform? Decryptor { get; set; }

    private long DecryptedLength { get; }

    public override void Flush()
    {
        GetBaseStream().Flush();
    }

    public override int Read(byte[] buffer, int offset, int count)
    {
        return GetBaseStream().Read(buffer, offset, count);
    }

#if NETSTANDARD2_1_OR_GREATER || NET8_0_OR_GREATER
    public override int Read(Span<byte> buffer)
    {
        return GetBaseStream().Read(buffer);
    }
#endif

    public override long Seek(long offset, SeekOrigin origin)
    {
        return GetBaseStream().Seek(offset, origin);
    }

    public override void SetLength(long value)
    {
        GetBaseStream().SetLength(value);
    }

    public override void Write(byte[] buffer, int offset, int count)
    {
        GetBaseStream().Write(buffer, offset, count);
    }

    protected override void Dispose(bool disposing)
    {
        try
        {
            if (disposing)
            {
                var stream = BaseStream;
                var decryptor = Decryptor;
                var cipher = Cipher;
                BaseStream = null;
                Decryptor = null;
                Cipher = null;
                ResourceCleanup.DisposeAll(null, stream, decryptor, cipher);
            }
        }
        finally
        {
            base.Dispose(disposing);
        }
    }

    private CryptoStream GetBaseStream()
    {
        var stream = BaseStream;
        ObjectDisposedException.ThrowIf(stream == null, this);
        return stream;
    }
}