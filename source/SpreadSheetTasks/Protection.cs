using System;
using System.Buffers.Binary;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text.RegularExpressions;

namespace SpreadSheetTasks
{
    /// <summary>
    /// Worksheet protection, mirroring xlspy's <c>SheetProtection</c>. The
    /// selection flags mean "allow selection"; the legacy password hash is
    /// Excel's 16-bit XOR hash (not encryption).
    /// </summary>
    public sealed class SheetProtection
    {
        private static readonly Regex HashedPasswordPattern =
            new(@"\A[0-9A-Fa-f]{1,4}\z", RegexOptions.CultureInvariant);

        public SheetProtection(
            bool enabled = true,
            bool selectLockedCells = true,
            bool selectUnlockedCells = true,
            string? password = null,
            string? hashedPassword = null)
        {
            ProtectionHash.ValidatePassword(password, nameof(password));
            if (hashedPassword is not null && !HashedPasswordPattern.IsMatch(hashedPassword))
            {
                throw new ArgumentException(
                    "hashed_password must be the legacy hash: up to four hex digits",
                    nameof(hashedPassword));
            }

            Enabled = enabled;
            SelectLockedCells = selectLockedCells;
            SelectUnlockedCells = selectUnlockedCells;
            Password = password;
            HashedPassword = hashedPassword;
        }

        public bool Enabled { get; }
        public bool SelectLockedCells { get; }
        public bool SelectUnlockedCells { get; }
        public string? Password { get; }
        public string? HashedPassword { get; }

        /// <summary>The legacy hash of the password (or the hash given directly), or <c>null</c>.</summary>
        public string? PasswordHash => HashedPassword ?? (Password is null ? null : ProtectionHash.PasswordHash(Password));

        internal string ToXml()
        {
            if (!Enabled)
            {
                return string.Empty;
            }

            string password = PasswordHash is null
                ? string.Empty
                : $" password=\"{PasswordHash}\"";
            return "<sheetProtection sheet=\"1\" objects=\"1\" scenarios=\"1\""
                + $" selectLockedCells=\"{(SelectLockedCells ? 0 : 1)}\""
                + $" selectUnlockedCells=\"{(SelectUnlockedCells ? 0 : 1)}\""
                + $"{password}/>";
        }
    }

    /// <summary>
    /// Workbook structure protection, mirroring xlspy's <c>WorkbookProtection</c>.
    /// This locks the workbook structure; it does not encrypt the file.
    /// </summary>
    public sealed class WorkbookProtection
    {
        public WorkbookProtection(bool lockStructure = true, string? password = null)
        {
            ProtectionHash.ValidatePassword(password, nameof(password));
            LockStructure = lockStructure;
            Password = password;
        }

        public bool LockStructure { get; }
        public string? Password { get; }

        /// <summary>The legacy hash of the password, or <c>null</c> when no password was given.</summary>
        public string? PasswordHash => Password is null ? null : ProtectionHash.PasswordHash(Password);

        internal string ToXml()
        {
            if (!LockStructure)
            {
                return string.Empty;
            }

            string password = PasswordHash is null
                ? string.Empty
                : $" workbookPassword=\"{PasswordHash}\"";
            return $"<workbookProtection lockStructure=\"1\"{password}/>";
        }
    }

    internal static class ProtectionHash
    {
        /// <summary>Excel's legacy worksheet/workbook password hash (four uppercase hex digits).</summary>
        internal static string PasswordHash(string password)
        {
            uint value = 0;
            for (int index = 1; index <= password.Length; index++)
            {
                uint code = (uint)password[index - 1] << index;
                value ^= (code & 0x7FFF) | (code >> 15);
            }
            value = (value ^ (uint)password.Length ^ 0xCE4B) & 0xFFFF;
            return value.ToString("X4", CultureInfo.InvariantCulture);
        }

        internal static void ValidatePassword(string? password, string parameterName)
        {
            if (password is null)
            {
                return;
            }
            if (password.Length > 15 || password.Any(c => c > 0x7F))
            {
                throw new ArgumentException(
                    "legacy protection passwords must be ASCII strings of at most 15 characters",
                    parameterName);
            }
        }
    }

    /// <summary>BIFF12 record helpers used by the XLSB writer for protection records.</summary>
    internal static class ProtectionBinary
    {
        internal const uint SheetProtectionRecordId = 0x217;
        internal const uint WorkbookProtectionRecordId = 0x216;
        internal const uint BookViewsBeginRecordId = 0x87;

        internal static byte[] BuildSheetProtectionRecord(SheetProtection protection)
        {
            if (!protection.Enabled)
            {
                return Array.Empty<byte>();
            }

            byte[] payload = new byte[66];
            ushort password = protection.PasswordHash is null
                ? (ushort)0
                : ushort.Parse(protection.PasswordHash, NumberStyles.HexNumber, CultureInfo.InvariantCulture);
            BinaryPrimitives.WriteUInt16LittleEndian(payload.AsSpan(0, 2), password);

            uint[] flags =
            [
                1, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0,
                protection.SelectLockedCells ? 1u : 0u,
                0, 0, 0,
                protection.SelectUnlockedCells ? 1u : 0u,
            ];
            for (int i = 0; i < flags.Length; i++)
            {
                BinaryPrimitives.WriteUInt32LittleEndian(payload.AsSpan(2 + i * 4, 4), flags[i]);
            }
            return BuildRecord(SheetProtectionRecordId, payload);
        }

        internal static byte[] BuildWorkbookProtectionRecord(WorkbookProtection protection)
        {
            if (!protection.LockStructure)
            {
                return Array.Empty<byte>();
            }

            byte[] payload = new byte[6];
            ushort password = protection.PasswordHash is null
                ? (ushort)0
                : ushort.Parse(protection.PasswordHash, NumberStyles.HexNumber, CultureInfo.InvariantCulture);
            BinaryPrimitives.WriteUInt16LittleEndian(payload.AsSpan(0, 2), password);
            BinaryPrimitives.WriteUInt16LittleEndian(payload.AsSpan(2, 2), 0);
            BinaryPrimitives.WriteUInt16LittleEndian(payload.AsSpan(4, 2), 1);
            return BuildRecord(WorkbookProtectionRecordId, payload);
        }

        /// <summary>
        /// Replaces the target record in a BIFF12 record chunk, inserting the
        /// replacement at its position (an empty replacement removes it).
        /// </summary>
        internal static byte[] ReplaceRecord(ReadOnlySpan<byte> chunk, uint recordId, ReadOnlySpan<byte> replacement)
        {
            using var output = new MemoryStream(chunk.Length);
            int index = 0;
            bool replaced = false;
            while (index < chunk.Length)
            {
                int headerStart = index;
                uint id = ReadVarint(chunk, ref index);
                int length = checked((int)ReadVarint(chunk, ref index));
                int dataEnd = index + length;
                if (dataEnd > chunk.Length)
                {
                    throw new InvalidOperationException("truncated BIFF12 record chunk");
                }
                if (id == recordId)
                {
                    if (!replaced)
                    {
                        output.Write(replacement);
                        replaced = true;
                    }
                }
                else
                {
                    output.Write(chunk.Slice(headerStart, dataEnd - headerStart));
                }
                index = dataEnd;
            }
            if (!replaced)
            {
                throw new InvalidOperationException($"BIFF12 record 0x{recordId:X} was not found.");
            }
            return output.ToArray();
        }

        /// <summary>Finds the byte offset of a BIFF12 record id/length header in a record chunk.</summary>
        internal static int FindRecordHeader(ReadOnlySpan<byte> chunk, uint recordId)
        {
            int index = 0;
            while (index < chunk.Length)
            {
                int headerStart = index;
                uint id = ReadVarint(chunk, ref index);
                int length = checked((int)ReadVarint(chunk, ref index));
                if (index + length > chunk.Length)
                {
                    throw new InvalidOperationException("truncated BIFF12 record chunk");
                }
                if (id == recordId)
                {
                    return headerStart;
                }
                index += length;
            }
            throw new InvalidOperationException($"BIFF12 record 0x{recordId:X} was not found.");
        }

        private static byte[] BuildRecord(uint recordId, ReadOnlySpan<byte> payload)
        {
            using var stream = new MemoryStream(payload.Length + 8);
            WriteVarint(stream, recordId);
            WriteVarint(stream, (uint)payload.Length);
            stream.Write(payload);
            return stream.ToArray();
        }

        private static void WriteVarint(Stream stream, uint value)
        {
            while (value >= 0x80)
            {
                stream.WriteByte((byte)((value & 0x7F) | 0x80));
                value >>= 7;
            }
            stream.WriteByte((byte)value);
        }

        private static uint ReadVarint(ReadOnlySpan<byte> data, ref int index)
        {
            uint value = 0;
            int shift = 0;
            while (true)
            {
                if (index >= data.Length)
                {
                    throw new InvalidOperationException("truncated BIFF12 varint");
                }
                byte b = data[index++];
                value |= (uint)(b & 0x7F) << shift;
                if ((b & 0x80) == 0)
                {
                    return value;
                }
                shift += 7;
                if (shift > 35)
                {
                    throw new InvalidOperationException("invalid BIFF12 varint");
                }
            }
        }
    }
}
