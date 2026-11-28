#nullable enable

using ExcelDataReader.Core;
using ExcelDataReader.Core.CompoundFormat;
using ExcelDataReader.Core.OfficeCrypto;
using ExcelDataReader.Exceptions;

namespace ExcelDataReader.Tests;

public class EncryptionTests
{
    [TestCase(false, false)]
    [TestCase(true, false)]
    [TestCase(false, true)]
    public void InvalidAgileMetadataPreservesContentAndXmlFailureDistinction(bool encryptedKey, bool malformedXml)
    {
        string element = encryptedKey
            ? "<keyEncryptors><keyEncryptor><encryptedKey xmlns=\"http://schemas.microsoft.com/office/2006/keyEncryptor/password\"/></keyEncryptor></keyEncryptors>"
            : "<keyData/>";
        string xml = malformedXml ? "<encryption" : $"<encryption xmlns=\"http://schemas.microsoft.com/office/2006/encryption\">{element}</encryption>";
        using var source = new MemoryStream();
        using (var writer = new BinaryWriter(source, System.Text.Encoding.UTF8, leaveOpen: true))
        {
            writer.Write((ushort)0x809);
            writer.Write((ushort)16);
            writer.Write((ushort)0x600);
            writer.Write((ushort)0x10);
            writer.Write(new byte[12]);
            byte[] metadata = System.Text.Encoding.UTF8.GetBytes(xml);
            writer.Write((ushort)0x2f);
            writer.Write((ushort)(10 + metadata.Length));
            writer.Write((ushort)1);
            writer.Write((ushort)4);
            writer.Write((ushort)4);
            writer.Write(0);
            writer.Write(metadata);
            writer.Write((ushort)0xa);
            writer.Write((ushort)0);
        }

        source.Position = 0;
        if (malformedXml)
            Assert.Throws<System.Xml.XmlException>(() => ExcelReaderFactory.CreateReader(source, new ExcelReaderConfiguration { LeaveOpen = true }));
        else
            Assert.Throws<ExcelReaderException>(() => ExcelReaderFactory.CreateReader(source, new ExcelReaderConfiguration { LeaveOpen = true }));
        Assert.That(source.CanRead, Is.True);
    }

    [TestCase(false)]
    [TestCase(true)]
    public void DecryptionOnlyAlgorithmsRejectEncryptionAndKeyGeneration(bool xor)
    {
        using System.Security.Cryptography.SymmetricAlgorithm algorithm = xor ? new XorManaged() : new RC4Managed();

        Assert.Throws<NotSupportedException>(() => algorithm.CreateEncryptor(new byte[16], null));
        Assert.Throws<NotSupportedException>(algorithm.GenerateIV);
        Assert.Throws<NotSupportedException>(algorithm.GenerateKey);
    }

    [TestCase(false)]
    [TestCase(true)]
    public void ReadOnlyCompoundAndAgileStreamsRejectWriting(bool decrypt)
    {
        using var source = Configuration.GetTestWorkbook("agile_AES128_SHA1_CBC_pwd_password.xlsx");
        var document = new CompoundDocument(source);
        var package = document.FindEntry("EncryptedPackage")!;
        using var input = new CompoundStream(document, source, package.StreamFirstSector, (int)package.StreamSize, package.IsEntryMiniStream, true);
        Stream stream = input;
        if (decrypt)
        {
            var info = document.FindEntry("EncryptionInfo")!;
            var encryption = EncryptionInfo.Create(document.ReadStream(source, info.StreamFirstSector, (int)info.StreamSize, info.IsEntryMiniStream));
            stream = encryption.CreateEncryptedPackageStream(input, encryption.GenerateSecretKey("password"));
        }

        using (stream)
        {
            Assert.That(stream.CanWrite, Is.False);
            Assert.Throws<NotSupportedException>(() => stream.Write(new byte[1], 0, 1));
            Assert.Throws<NotSupportedException>(() => stream.SetLength(0));
            Assert.Throws<NotSupportedException>(() => stream.WriteByte(0));
        }
    }

    [Test]
    public void AgileReadValidatesBufferArguments()
    {
        using var source = Configuration.GetTestWorkbook("agile_AES128_SHA1_CBC_pwd_password.xlsx");
        var document = new CompoundDocument(source);
        var info = document.FindEntry("EncryptionInfo")!;
        var encryption = EncryptionInfo.Create(document.ReadStream(source, info.StreamFirstSector, (int)info.StreamSize, info.IsEntryMiniStream));
        var package = document.FindEntry("EncryptedPackage")!;
        using var input = new CompoundStream(document, source, package.StreamFirstSector, (int)package.StreamSize, package.IsEntryMiniStream, true);
        using var stream = encryption.CreateEncryptedPackageStream(input, encryption.GenerateSecretKey("password"));
        var buffer = new byte[4];

        Assert.That(Assert.Throws<ArgumentNullException>(() => _ = stream.Read(null!, 0, 0))!.ParamName, Is.EqualTo("buffer"));
        Assert.That(Assert.Throws<ArgumentNullException>(() => _ = stream.Read(null!, -1, -1))!.ParamName, Is.EqualTo("buffer"));
        (int Offset, int Count, string ParamName)[] invalidRanges =
        [
            (-1, 0, "offset"),
            (int.MinValue, -1, "offset"),
            (0, -1, "count"),
            (3, 2, "count"),
            (5, 0, "count"),
            (int.MaxValue, 0, "count"),
            (1, int.MaxValue, "count"),
        ];
        foreach (var range in invalidRanges)
        {
            var exception = Assert.Throws<ArgumentOutOfRangeException>(() => _ = stream.Read(buffer, range.Offset, range.Count));
            Assert.That(exception!.ParamName, Is.EqualTo(range.ParamName));
        }

        Assert.That(stream.Position, Is.Zero);
        Assert.That(stream.Read(buffer, buffer.Length, 0), Is.Zero);
        Assert.That(stream.Read(buffer, 1, 2), Is.EqualTo(2));
        Assert.That(buffer, Is.EqualTo(new byte[] { 0, 0x50, 0x4b, 0 }));
        stream.Dispose();
        Assert.Throws<ArgumentNullException>(() => _ = stream.Read(null!, 0, 0));
        Assert.Throws<ObjectDisposedException>(() => _ = stream.Read(buffer, 0, 0));
    }

    [TestCase(false)]
    [TestCase(true)]
    public void CleanupAttemptsEveryResourceAndPreservesFirstFailure(bool operationFailed)
    {
        var first = new DisposalTrackingStream([]) { DisposeError = new IOException("First cleanup failure.") };
        var second = new DisposalTrackingStream([]) { DisposeError = new IOException("Second cleanup failure.") };
        var original = new InvalidOperationException("Operation failed.");

        void FailAndCleanup()
        {
            try
            {
                throw original;
            }
            catch (Exception error)
            {
                ResourceCleanup.DisposeAll(error, first, second);
                throw;
            }
        }

        if (operationFailed)
            Assert.That(Assert.Throws<InvalidOperationException>(FailAndCleanup), Is.SameAs(original));
        else
            Assert.That(Assert.Throws<IOException>(() => ResourceCleanup.DisposeAll(null, first, second)), Is.SameAs(first.DisposeError));

        Assert.That(first.DisposeCount, Is.EqualTo(1));
        Assert.That(second.DisposeCount, Is.EqualTo(1));
    }

    [TestCase(3)]
    [TestCase(4)]
    public void ExtensibleEncryptionIsRecognizedButNotSupported(byte majorVersion)
    {
        Assert.Throws<NotSupportedException>(() => EncryptionInfo.Create([majorVersion, 0, 3, 0]));
    }

    [Test]
    public void StandardAesEncryptionRejectsBlockKeyGeneration()
    {
        using var source = Configuration.GetTestWorkbook("standard_AES256_SHA1_ECB_pwd_password.xlsx");
        var document = new CompoundDocument(source);
        var info = document.FindEntry("EncryptionInfo")!;
        var encryption = EncryptionInfo.Create(document.ReadStream(source, info.StreamFirstSector, (int)info.StreamSize, info.IsEntryMiniStream));

        Assert.Throws<InvalidOperationException>(() => encryption.GenerateBlockKey(0, new byte[32], new byte[CryptoHelpers.MaxHashSize]));
    }

    [TestCase(0L)]
    [TestCase(2147483647L)]
    [TestCase(2147483648L)]
    [TestCase(4294967295L)]
    [TestCase(4294967296L)]
    [TestCase(long.MaxValue)]
    public void StandardPackageReadsFullUnsignedLength(long length)
    {
        var encryption = GetStandardEncryption();
        using var buffer = new MemoryStream();
        using (var writer = new BinaryWriter(buffer, System.Text.Encoding.UTF8, leaveOpen: true))
            writer.Write((ulong)length);
        using var input = new ShortReadStream(buffer.ToArray());
        using var decrypted = encryption.CreateEncryptedPackageStream(input, new byte[32]);
        Assert.That(decrypted.Length, Is.EqualTo(length));
        Assert.That(input.Position, Is.EqualTo(8));
    }

    [Test]
    public void StandardPackageRejectsTruncatedLength()
    {
        var encryption = GetStandardEncryption();
        for (int length = 0; length < 8; length++)
        {
            using var input = new ShortReadStream(new byte[length]);
            Assert.Throws<EndOfStreamException>(() => encryption.CreateEncryptedPackageStream(input, new byte[32]), $"Length {length}");
        }
    }

    [Test]
    public void StandardPackageRejectsLengthBeyondStreamLimit()
    {
        var encryption = GetStandardEncryption();
        using var input = new ShortReadStream([0, 0, 0, 0, 0, 0, 0, 0x80]);
        Assert.Throws<System.Security.Cryptography.CryptographicException>(() => encryption.CreateEncryptedPackageStream(input, new byte[32]));
    }

    [TestCase(0)]
    [TestCase(4)]
    [TestCase(-1)]
    public void StandardPackageDisposalHandlesUnreadPartialAndCompleteReads(int readCount)
    {
        using var source = Configuration.GetTestWorkbook("standard_AES256_SHA1_ECB_pwd_password.xlsx");
        var document = new CompoundDocument(source);
        var info = document.FindEntry("EncryptionInfo")!;
        var encryption = EncryptionInfo.Create(document.ReadStream(source, info.StreamFirstSector, (int)info.StreamSize, info.IsEntryMiniStream));
        var package = document.FindEntry("EncryptedPackage")!;
        using var input = new DisposalTrackingStream(document.ReadStream(source, package.StreamFirstSector, (int)package.StreamSize, package.IsEntryMiniStream));
        var decrypted = encryption.CreateEncryptedPackageStream(input, encryption.GenerateSecretKey("password"));
        try
        {
            if (readCount < 0)
                decrypted.CopyTo(Stream.Null);
            else if (readCount > 0)
                Assert.That(decrypted.Read(new byte[readCount], 0, readCount), Is.EqualTo(readCount));
        }
        finally
        {
            Assert.DoesNotThrow(decrypted.Dispose);
        }

        Assert.That(input.CanRead, Is.False);
        Assert.Throws<ObjectDisposedException>(() => _ = decrypted.Read(new byte[1], 0, 1));
        Assert.DoesNotThrow(decrypted.Dispose);
        Assert.That(input.DisposeCount, Is.EqualTo(1));
    }

    [Test]
    public void StandardPackageDisposalPropagatesFailureWithoutRetryingDisposedResources()
    {
        using var source = Configuration.GetTestWorkbook("standard_AES256_SHA1_ECB_pwd_password.xlsx");
        var document = new CompoundDocument(source);
        var info = document.FindEntry("EncryptionInfo")!;
        var encryption = EncryptionInfo.Create(document.ReadStream(source, info.StreamFirstSector, (int)info.StreamSize, info.IsEntryMiniStream));
        var package = document.FindEntry("EncryptedPackage")!;
        var input = new DisposalTrackingStream(document.ReadStream(source, package.StreamFirstSector, (int)package.StreamSize, package.IsEntryMiniStream))
        {
            DisposeError = new IOException("Disposal failed.")
        };
        var decrypted = encryption.CreateEncryptedPackageStream(input, encryption.GenerateSecretKey("password"));
        Assert.That(decrypted.Read(new byte[4], 0, 4), Is.EqualTo(4));

        Assert.That(Assert.Throws<IOException>(decrypted.Dispose), Is.SameAs(input.DisposeError));
        Assert.That(input.CanRead, Is.False);
        Assert.Throws<ObjectDisposedException>(() => _ = decrypted.Read(new byte[1], 0, 1));
        Assert.DoesNotThrow(decrypted.Dispose);
        Assert.That(input.DisposeCount, Is.EqualTo(1));
    }

    [Test]
    public void AgileSegmentsPreservePlaintextAcrossReadsAndSeeks(
        [Values("agile_AES128_SHA1_CBC_pwd_password.xlsx", "agile_AES192_SHA512_CBC_pwd_password.xlsx", "agile_DESede_SHA384_CBC_pwd_password.xlsx", "agile_DES_MD5_CBC_pwd_password.xlsx", "agile_RC2_SHA1_CBC_pwd_password.xlsx")] string file,
        [Values(0, 1, 4096, 4097, (3 * 4096) - 13)] int length)
    {
        using var source = Configuration.GetTestWorkbook(file);
        var document = new CompoundDocument(source);
        var info = document.FindEntry("EncryptionInfo")!;
        var encryption = (AgileEncryption)EncryptionInfo.Create(document.ReadStream(source, info.StreamFirstSector, (int)info.StreamSize, info.IsEntryMiniStream));
        var key = encryption.GenerateSecretKey("password");
        var expected = new byte[length];
        new Random(42).NextBytes(expected);
        using var package = new MemoryStream();
        package.Write(BitConverter.GetBytes((long)expected.Length), 0, 8);
        using (var cipher = encryption.CreateCipher())
        {
            cipher.Padding = System.Security.Cryptography.PaddingMode.Zeros;
            for (int segment = 0; segment * 4096 < length; segment++)
            {
                using var encryptor = cipher.CreateEncryptor(key, encryption.GenerateBlockKey(segment, encryption.SaltValue));
                var bytes = encryptor.TransformFinalBlock(expected, segment * 4096, Math.Min(4096, expected.Length - (segment * 4096)));
                package.Write(bytes, 0, bytes.Length);
            }
        }

        package.Position = 0;
        using var decrypted = encryption.CreateEncryptedPackageStream(package, key);
        var actual = new byte[expected.Length];
        int offset = 0;
        while (offset < actual.Length)
        {
            int count = Math.Min(1337, actual.Length - offset);
            Assert.That(decrypted.Read(actual, offset, count), Is.EqualTo(count));
            offset += count;
        }

        Assert.That(actual, Is.EqualTo(expected));
        foreach (int position in new[] { 4095, 8192, 1, 4096, 0 }.Where(position => position <= length))
        {
            Assert.That(decrypted.Seek(position, SeekOrigin.Begin), Is.EqualTo(position));
            var bytes = new byte[17];
            int count = Math.Min(bytes.Length, length - position);
            Assert.That(decrypted.Read(bytes, 0, bytes.Length), Is.EqualTo(count));
            Assert.That(bytes.Take(count), Is.EqualTo(expected.Skip(position).Take(count)));
            Assert.That(bytes.Skip(count), Is.All.Zero);
        }

        decrypted.Position = length;
        Assert.That(decrypted.Read(actual, 0, 0), Is.Zero);
        Assert.That(decrypted.Read(new byte[1], 0, 1), Is.Zero);
        Assert.That(decrypted.ReadByte(), Is.EqualTo(-1));
        Assert.That(decrypted.Seek(length + 4096L, SeekOrigin.Begin), Is.EqualTo(length + 4096L));
        Assert.That(decrypted.Position, Is.EqualTo(length + 4096L));
        Assert.That(decrypted.Read(new byte[1], 0, 1), Is.Zero);
        decrypted.Position = 0;
        using var copied = new MemoryStream();
        decrypted.CopyTo(copied);
        Assert.That(copied.ToArray(), Is.EqualTo(expected));

        foreach (int missing in new[] { 1, 4096 }.Where(missing => missing < package.Length))
        {
            byte[] truncated = package.ToArray();
            Array.Resize(ref truncated, truncated.Length - missing);
            Assert.Throws<EndOfStreamException>(() =>
            {
                using var input = new MemoryStream(truncated);
                using var reader = encryption.CreateEncryptedPackageStream(input, key);
                reader.CopyTo(Stream.Null);
            });
        }
    }

    [TestCase("")]
    [TestCase("password")]
    [TestCase("\u00e5\u4e2d\ud83d\ude00")]
    [TestCase("\ud800x\udc00")]
    public void SaltedPasswordEncodingPreservesUnicodeAndFallback(string password)
    {
        byte[] salt = [0, 255, 17];
        var expected = salt.Concat(System.Text.Encoding.Unicode.GetBytes(password)).ToArray();

        Assert.That(CryptoHelpers.EncodeSaltedPassword(password, salt), Is.EqualTo(expected));
        Assert.That(salt, Is.EqualTo(new byte[] { 0, 255, 17 }));
        Assert.That(CryptoHelpers.EncodeSaltedPassword(password, []), Is.EqualTo(System.Text.Encoding.Unicode.GetBytes(password)));
    }

    [TestCase("agile_AES128_SHA1_CBC_pwd_password.xlsx", "password")]
    [TestCase("agile_AES192_SHA512_CBC_pwd_password.xlsx", "password")]
    [TestCase("standard_AES256_SHA1_ECB_pwd_password.xlsx", "password")]
    [TestCase("Issue289.xlsx", "VelvetSweatshop")]
    public void VerifiedKeyMatchesIndependentDerivationWithoutRetainingFailedAttempts(string file, string password)
    {
        using var source = Configuration.GetTestWorkbook(file);
        var document = new CompoundDocument(source);
        var info = document.FindEntry("EncryptionInfo")!;
        var encryption = EncryptionInfo.Create(document.ReadStream(source, info.StreamFirstSector, (int)info.StreamSize, info.IsEntryMiniStream));

        Assert.That(encryption.TryVerifyPassword("wrongpassword", out var failedKey), Is.False);
        Assert.That(failedKey, Is.Null);
        Assert.That(encryption.TryVerifyPassword(password, out var key), Is.True);
        Assert.That(key, Is.EqualTo(encryption.GenerateSecretKey(password)));

        Assert.That(encryption.TryVerifyPassword("wrongpassword", out failedKey), Is.False);
        Assert.That(failedKey, Is.Null);
        Assert.That(encryption.TryVerifyPassword(password, out var repeatedKey), Is.True);
        Assert.That(repeatedKey, Is.EqualTo(key));

        var package = document.FindEntry("EncryptedPackage")!;
        using var decrypted = encryption.CreateEncryptedPackageStream(
            new CompoundStream(document, source, package.StreamFirstSector, (int)package.StreamSize, package.IsEntryMiniStream, true), key!);
        var signature = new byte[4];
        Assert.That(decrypted.Read(signature, 0, signature.Length), Is.EqualTo(signature.Length));
        Assert.That(signature, Is.EqualTo(new byte[] { 0x50, 0x4b, 0x03, 0x04 }));
    }

    [TestCase("Issue289.xlsx", null, "aaaaaaa")]
    [TestCase("Issue289.xlsx", "wrongpassword", "aaaaaaa")]
    [TestCase("protectedsheet-xxx.xls", null, "x")]
    [TestCase("protectedsheet-xxx.xls", "wrongpassword", "x")]
    public void MagicPasswordStillTakesPrecedenceOverSuppliedPassword(string file, string? password, string expected)
    {
        using var reader = ExcelReaderFactory.CreateReader(
            Configuration.GetTestWorkbook(file),
            new ExcelReaderConfiguration { Password = password });

        for (int pass = 0; pass < 2; pass++)
        {
            Assert.That(reader.Read(), Is.True);
            Assert.That(reader.GetString(0), Is.EqualTo(expected));
            reader.Reset();
        }
    }

    [Test]
    public void AgilePackageDisposalPropagatesFailureWithoutRetryingDisposedResources()
    {
        using var source = Configuration.GetTestWorkbook("agile_AES128_SHA1_CBC_pwd_password.xlsx");
        var document = new CompoundDocument(source);
        var info = document.FindEntry("EncryptionInfo")!;
        var encryption = EncryptionInfo.Create(document.ReadStream(source, info.StreamFirstSector, (int)info.StreamSize, info.IsEntryMiniStream));
        var package = document.FindEntry("EncryptedPackage")!;
        var input = new DisposalTrackingStream(document.ReadStream(source, package.StreamFirstSector, (int)package.StreamSize, package.IsEntryMiniStream))
        {
            DisposeError = new IOException("Disposal failed.")
        };
        var decrypted = encryption.CreateEncryptedPackageStream(input, encryption.GenerateSecretKey("password"));

        Assert.That(Assert.Throws<IOException>(decrypted.Dispose), Is.SameAs(input.DisposeError));
        Assert.That(input.CanRead, Is.False);
        Assert.DoesNotThrow(decrypted.Dispose);
        Assert.Throws<ObjectDisposedException>(() => _ = decrypted.Read(new byte[1], 0, 1));
        Assert.Throws<ObjectDisposedException>(() => decrypted.Seek(0, SeekOrigin.Begin));
        Assert.That(input.DisposeCount, Is.EqualTo(1));
    }

    private static StandardEncryption GetStandardEncryption()
    {
        using var source = Configuration.GetTestWorkbook("standard_AES256_SHA1_ECB_pwd_password.xlsx");
        var document = new CompoundDocument(source);
        var info = document.FindEntry("EncryptionInfo")!;
        return (StandardEncryption)EncryptionInfo.Create(document.ReadStream(source, info.StreamFirstSector, (int)info.StreamSize, info.IsEntryMiniStream));
    }

    private sealed class ShortReadStream(byte[] bytes) : MemoryStream(bytes)
    {
        public override int Read(byte[] buffer, int offset, int count) => base.Read(buffer, offset, Math.Min(count, 1));

#if !NETFRAMEWORK
        public override int Read(Span<byte> buffer) => base.Read(buffer[..Math.Min(buffer.Length, 1)]);
#endif
    }

    private sealed class DisposalTrackingStream(byte[] bytes) : MemoryStream(bytes)
    {
        public IOException? DisposeError { get; set; }

        public int DisposeCount { get; private set; }

        protected override void Dispose(bool disposing)
        {
            base.Dispose(disposing);
            if (disposing)
            {
                DisposeCount++;
                if (DisposeError != null)
                    throw DisposeError;
            }
        }
    }
}