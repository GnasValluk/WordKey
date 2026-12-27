using System.Buffers.Binary;
using System.Text;

namespace WordKey.Engine.Legacy;

/// <summary>
/// Validates a Word 97–2003 binary document (<c>.doc</c>, an OLE/CFB compound file) before any
/// conversion is attempted: rejects non-CFB content, missing/invalid Word FIB, encrypted
/// documents and VBA macro projects. This keeps Microsoft Word automation away from password
/// prompts and macro code while giving the user a specific error code.
/// </summary>
internal static class LegacyDocProbe
{
    public const long MaxBytes = 200L * 1024 * 1024;
    private static readonly byte[] CfbMagic = { 0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1 };

    private const ushort Word97Identifier = 0xA5EC;
    private const ushort FibFlagEncrypted = 0x0100;

    public static void Validate(string fullPath)
    {
        FileStream stream;
        try
        {
            stream = new FileStream(fullPath, FileMode.Open, FileAccess.Read, FileShare.Read);
        }
        catch (FileNotFoundException ex)
        {
            throw new WordKeyException(WordKeyErrorCode.FileNotFound, $"Không tìm thấy tệp: {Path.GetFileName(fullPath)}", fullPath, ex);
        }
        catch (DirectoryNotFoundException ex)
        {
            throw new WordKeyException(WordKeyErrorCode.FileNotFound, $"Không tìm thấy tệp: {Path.GetFileName(fullPath)}", fullPath, ex);
        }
        catch (UnauthorizedAccessException ex)
        {
            throw new WordKeyException(WordKeyErrorCode.AccessDenied, "Không có quyền đọc tệp này.", fullPath, ex);
        }
        catch (IOException ex)
        {
            throw new WordKeyException(WordKeyErrorCode.FileLocked, "Không đọc được tệp. Tệp có thể đang được mở hoặc bị khóa.", fullPath, ex);
        }

        using (stream)
        {
            var length = stream.Length;
            if (length == 0)
            {
                throw new WordKeyException(WordKeyErrorCode.NotADocx, "Tệp rỗng hoặc không đọc được.", fullPath);
            }
            if (length > MaxBytes)
            {
                throw new WordKeyException(WordKeyErrorCode.TooLarge, "Tệp quá lớn nên không xử lý được.", fullPath);
            }

            var magic = new byte[Math.Min(8, (int)length)];
            ReadFully(stream, 0, magic);
            if (magic.Length < CfbMagic.Length || !magic.AsSpan().SequenceEqual(CfbMagic))
            {
                throw new WordKeyException(WordKeyErrorCode.NotADocx, "Tệp không phải tài liệu Word .doc hợp lệ.", fullPath);
            }

            CompoundFile cfb;
            try
            {
                cfb = new CompoundFile(stream);
            }
            catch (InvalidDataException ex)
            {
                throw new WordKeyException(WordKeyErrorCode.CorruptDocument, "Tệp .doc bị hỏng hoặc không đúng định dạng.", fullPath, ex);
            }

            DirEntry? wordDocument = null;
            var hasMacros = false;
            var encryptedMarker = false;
            foreach (var entry in cfb.Entries)
            {
                if (entry.Name.Length == 0) continue;
                if (entry.Name.Equals("EncryptedPackage", StringComparison.OrdinalIgnoreCase) ||
                    entry.Name.Equals("EncryptionInfo", StringComparison.OrdinalIgnoreCase))
                {
                    encryptedMarker = true;
                }
                else if (entry.Name.Equals("Macros", StringComparison.OrdinalIgnoreCase) ||
                         entry.Name.Equals("_VBA_PROJECT_CUR", StringComparison.OrdinalIgnoreCase))
                {
                    hasMacros = true;
                }
                else if (wordDocument is null && entry.Type == 2 && entry.Name.Equals("WordDocument", StringComparison.OrdinalIgnoreCase))
                {
                    wordDocument = entry;
                }
            }

            if (encryptedMarker)
            {
                throw new WordKeyException(WordKeyErrorCode.EncryptedDocument, "Tệp được mã hóa nên không xử lý được.", fullPath);
            }
            if (hasMacros)
            {
                throw new WordKeyException(
                    WordKeyErrorCode.UnsupportedFormat,
                    "Tệp có macro (.doc). Lưu tệp không có macro thành .docx trong Word rồi thử lại.",
                    fullPath);
            }
            if (wordDocument is null)
            {
                throw new WordKeyException(WordKeyErrorCode.NotADocx, "Tệp không phải tài liệu Word .doc hợp lệ.", fullPath);
            }

            byte[] fib;
            try
            {
                fib = cfb.ReadEntryBytes(wordDocument.Value, 16);
            }
            catch (InvalidDataException ex)
            {
                throw new WordKeyException(WordKeyErrorCode.CorruptDocument, "Tệp .doc bị hỏng hoặc không đúng định dạng.", fullPath, ex);
            }
            if (fib.Length < 12)
            {
                throw new WordKeyException(WordKeyErrorCode.CorruptDocument, "Tệp .doc bị hỏng hoặc không đúng định dạng.", fullPath);
            }

            var identifier = BinaryPrimitives.ReadUInt16LittleEndian(fib);
            if (identifier != Word97Identifier)
            {
                throw new WordKeyException(WordKeyErrorCode.NotADocx, "Tệp không phải tài liệu Word .doc hợp lệ.", fullPath);
            }

            var flags = BinaryPrimitives.ReadUInt16LittleEndian(fib.AsSpan(0x0A));
            if ((flags & FibFlagEncrypted) != 0)
            {
                throw new WordKeyException(WordKeyErrorCode.EncryptedDocument, "Tệp được mã hóa nên không xử lý được.", fullPath);
            }
        }
    }

    private static void ReadFully(Stream stream, long offset, Span<byte> buffer)
    {
        stream.Position = offset;
        stream.ReadExactly(buffer);
    }

    private readonly record struct DirEntry(string Name, byte Type, uint StartSector, ulong Size);

    /// <summary>Minimal read-only MS-CFB (OLE compound file) reader: FAT, directory and mini stream.</summary>
    private sealed class CompoundFile
    {
        private const uint FreeSect = 0xFFFFFFFF;
        private const uint EndOfChain = 0xFFFFFFFE;
        private const uint FatSect = 0xFFFFFFFD;
        private const uint DifSect = 0xFFFFFFFC;
        private const uint MiniCutoff = 4096;
        private const int MiniSectorSize = 64;
        private const uint MaxRegularSector = 0xFFFFFFFA;

        private readonly Stream _stream;
        private readonly long _length;
        private readonly int _sectorSize;
        private readonly int _majorVersion;
        private readonly uint _firstMiniFatSector;
        private readonly uint _miniFatSectorCount;
        private readonly uint[] _fat;
        private readonly DirEntry[] _entries;
        private uint[]? _miniFat;
        private byte[]? _miniStream;

        public CompoundFile(Stream stream)
        {
            _stream = stream;
            _length = stream.Length;
            if (_length < 512)
            {
                throw new InvalidDataException("CFB header is truncated.");
            }

            var header = new byte[512];
            ReadFully(_stream, 0, header);
            _majorVersion = BinaryPrimitives.ReadUInt16LittleEndian(header.AsSpan(0x1A));
            var sectorShift = BinaryPrimitives.ReadUInt16LittleEndian(header.AsSpan(0x1E));
            if (sectorShift is not (9 or 12))
            {
                throw new InvalidDataException("Unsupported CFB sector size.");
            }
            _sectorSize = 1 << sectorShift;
            var miniShift = BinaryPrimitives.ReadUInt16LittleEndian(header.AsSpan(0x20));
            if (miniShift != 6)
            {
                throw new InvalidDataException("Unsupported CFB mini sector size.");
            }

            var fatSectorCount = BinaryPrimitives.ReadUInt32LittleEndian(header.AsSpan(0x2C));
            var firstDirectorySector = BinaryPrimitives.ReadUInt32LittleEndian(header.AsSpan(0x30));
            _firstMiniFatSector = BinaryPrimitives.ReadUInt32LittleEndian(header.AsSpan(0x3C));
            _miniFatSectorCount = BinaryPrimitives.ReadUInt32LittleEndian(header.AsSpan(0x40));
            var firstDifatSector = BinaryPrimitives.ReadUInt32LittleEndian(header.AsSpan(0x44));
            var difatSectorCount = BinaryPrimitives.ReadUInt32LittleEndian(header.AsSpan(0x48));

            var totalSectors = _length / _sectorSize;
            if (fatSectorCount == 0 || fatSectorCount > (uint)totalSectors || _miniFatSectorCount > (uint)totalSectors)
            {
                throw new InvalidDataException("Invalid CFB header counts.");
            }

            var entriesPerSector = _sectorSize / 4;
            if (fatSectorCount > int.MaxValue / entriesPerSector)
            {
                throw new InvalidDataException("FAT is too large.");
            }

            var fatSectorIds = new List<uint>((int)fatSectorCount);
            for (var i = 0; i < 109 && fatSectorIds.Count < fatSectorCount; i++)
            {
                var sector = BinaryPrimitives.ReadUInt32LittleEndian(header.AsSpan(0x4C + i * 4));
                if (sector <= MaxRegularSector) fatSectorIds.Add(sector);
            }

            var difat = firstDifatSector;
            var difatVisited = 0u;
            while (fatSectorIds.Count < fatSectorCount && difat != EndOfChain && difat != FreeSect)
            {
                if (difat > MaxRegularSector || difatVisited++ >= difatSectorCount || difatVisited > (uint)totalSectors)
                {
                    throw new InvalidDataException("Invalid DIFAT chain.");
                }

                var sectorBytes = ReadSector(difat);
                for (var i = 0; i < entriesPerSector - 1 && fatSectorIds.Count < fatSectorCount; i++)
                {
                    var sector = BinaryPrimitives.ReadUInt32LittleEndian(sectorBytes.AsSpan(i * 4));
                    if (sector <= MaxRegularSector) fatSectorIds.Add(sector);
                }
                difat = BinaryPrimitives.ReadUInt32LittleEndian(sectorBytes.AsSpan((entriesPerSector - 1) * 4));
            }

            if (fatSectorIds.Count < fatSectorCount)
            {
                throw new InvalidDataException("CFB FAT list is incomplete.");
            }

            _fat = new uint[fatSectorIds.Count * entriesPerSector];
            for (var i = 0; i < fatSectorIds.Count; i++)
            {
                var sectorBytes = ReadSector(fatSectorIds[i]);
                for (var j = 0; j < entriesPerSector; j++)
                {
                    _fat[i * entriesPerSector + j] = BinaryPrimitives.ReadUInt32LittleEndian(sectorBytes.AsSpan(j * 4));
                }
            }

            // The directory stream is normally tiny; cap it defensively.
            var directoryBytes = ReadFatChain(firstDirectorySector, Math.Min(_length, 64L * 1024 * 1024), allowZeroLength: false);
            var entryCount = directoryBytes.Length / 128;
            if (entryCount == 0)
            {
                throw new InvalidDataException("Empty CFB directory.");
            }

            _entries = new DirEntry[entryCount];
            for (var i = 0; i < entryCount; i++)
            {
                var offset = i * 128;
                var nameLength = BinaryPrimitives.ReadUInt16LittleEndian(directoryBytes.AsSpan(offset + 0x40));
                var type = directoryBytes[offset + 0x42];
                if (type == 0 || nameLength < 2 || nameLength > 64 || (nameLength & 1) != 0)
                {
                    _entries[i] = new DirEntry(string.Empty, 0, 0, 0);
                    continue;
                }

                var name = Encoding.Unicode.GetString(directoryBytes, offset, nameLength - 2);
                var start = BinaryPrimitives.ReadUInt32LittleEndian(directoryBytes.AsSpan(offset + 0x74));
                ulong size = BinaryPrimitives.ReadUInt64LittleEndian(directoryBytes.AsSpan(offset + 0x78));
                if (_majorVersion == 3)
                {
                    // Version 3 files can leave garbage in the upper 32 bits.
                    size &= 0xFFFFFFFFUL;
                }
                _entries[i] = new DirEntry(name, type, start, size);
            }

            if (_entries[0].Type != 5)
            {
                throw new InvalidDataException("CFB root entry is missing.");
            }
        }

        public IReadOnlyList<DirEntry> Entries => _entries;

        public byte[] ReadEntryBytes(DirEntry entry, int maxBytes)
        {
            if (entry.Size == 0 || entry.StartSector == EndOfChain || entry.StartSector == FreeSect)
            {
                return Array.Empty<byte>();
            }

            var take = (int)Math.Min((ulong)maxBytes, entry.Size);
            if (take <= 0) return Array.Empty<byte>();

            if (entry.Size < MiniCutoff)
            {
                var miniFat = GetMiniFat();
                var needed = (take + MiniSectorSize - 1) / MiniSectorSize;
                var indices = new List<uint>(needed);
                var current = entry.StartSector;
                for (var i = 0; i < needed; i++)
                {
                    if (current >= (uint)miniFat.Length || current == EndOfChain || current == FreeSect)
                    {
                        throw new InvalidDataException("Invalid mini sector chain.");
                    }
                    indices.Add(current);
                    current = miniFat[current];
                }

                EnsureMiniStream();
                if (_miniStream is null) throw new InvalidDataException("Missing mini stream.");

                var result = new byte[take];
                var written = 0;
                foreach (var index in indices)
                {
                    var offset = (long)index * MiniSectorSize;
                    if (offset + MiniSectorSize > _miniStream.Length)
                    {
                        throw new InvalidDataException("Mini sector out of range.");
                    }
                    var chunk = Math.Min(MiniSectorSize, take - written);
                    Array.Copy(_miniStream, offset, result, written, chunk);
                    written += chunk;
                }
                return result;
            }

            return ReadFatChain(entry.StartSector, take, allowZeroLength: false);
        }

        private uint[] GetMiniFat()
        {
            if (_miniFat is not null) return _miniFat;
            if (_miniFatSectorCount == 0 || _firstMiniFatSector == EndOfChain || _firstMiniFatSector == FreeSect)
            {
                _miniFat = Array.Empty<uint>();
                return _miniFat;
            }

            var bytes = ReadFatChain(_firstMiniFatSector, (long)_miniFatSectorCount * _sectorSize, allowZeroLength: false);
            var result = new uint[bytes.Length / 4];
            for (var i = 0; i < result.Length; i++)
            {
                result[i] = BinaryPrimitives.ReadUInt32LittleEndian(bytes.AsSpan(i * 4));
            }
            _miniFat = result;
            return result;
        }

        private void EnsureMiniStream()
        {
            if (_miniStream is not null) return;
            var root = _entries[0];
            if (root.StartSector == EndOfChain || root.StartSector == FreeSect || root.Size == 0)
            {
                _miniStream = Array.Empty<byte>();
                return;
            }
            var size = (int)Math.Min(root.Size, (ulong)Math.Min(_length, 64L * 1024 * 1024));
            _miniStream = ReadFatChain(root.StartSector, size, allowZeroLength: true);
        }

        private byte[] ReadFatChain(uint startSector, long maxBytes, bool allowZeroLength)
        {
            if (maxBytes <= 0)
            {
                if (allowZeroLength) return Array.Empty<byte>();
                throw new InvalidDataException("Invalid stream length.");
            }

            using var buffer = new MemoryStream((int)Math.Min(maxBytes, 1024 * 1024));
            var current = startSector;
            var steps = 0L;
            var stepLimit = (long)_fat.Length + 1;
            while (current != EndOfChain)
            {
                if (current >= (uint)_fat.Length || current == FreeSect || current == FatSect || current == DifSect)
                {
                    throw new InvalidDataException("Invalid FAT sector chain.");
                }
                if (steps++ > stepLimit)
                {
                    throw new InvalidDataException("FAT sector chain loop.");
                }

                var sectorBytes = ReadSector(current);
                var take = (int)Math.Min(sectorBytes.Length, maxBytes - buffer.Length);
                buffer.Write(sectorBytes, 0, take);
                if (buffer.Length >= maxBytes) break;
                current = _fat[current];
            }

            return buffer.ToArray();
        }

        private byte[] ReadSector(uint sector)
        {
            if (sector > MaxRegularSector)
            {
                throw new InvalidDataException("Invalid sector reference.");
            }
            var offset = ((long)sector + 1) * _sectorSize;
            if (offset < 0 || offset + _sectorSize > _length)
            {
                throw new InvalidDataException("Sector is outside the file.");
            }
            var buffer = new byte[_sectorSize];
            try
            {
                ReadFully(_stream, offset, buffer);
            }
            catch (EndOfStreamException ex)
            {
                throw new InvalidDataException("Unexpected end of CFB file.", ex);
            }
            return buffer;
        }
    }
}
