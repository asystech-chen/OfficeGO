using System;
using System.Numerics;

namespace OfficeInstaller.Core
{
    /// <summary>Fields decoded from a `pkey2009` product key.</summary>
    public sealed class DecodedProductKey
    {
        public int Group;
        public long Serial;
        public int Checksum;
        public bool ChecksumValid;
        public bool Upgrade;
        public string Canonical;
    }

    /// <summary>
    /// Decodes Windows 8+ / Office 2013+ product keys (the `pkey2009`
    /// scheme). The 25 characters encode a 115-bit number: group id (20
    /// bits), serial (30), security value (53), checksum (10), upgrade
    /// flag, and the position of the `N` marker.
    ///
    /// This is pure arithmetic: no DLL and no network access.
    /// </summary>
    public static class KeyDecoder
    {
        private const int ChecksumShift = 103;
        private const int ChecksumMask = 0x3FF;

        public static bool TryDecode(string key, out DecodedProductKey decoded)
        {
            decoded = null;

            string canonical;
            string digits;
            if (ProductKeyFormat.Validate(key, out canonical, out digits) != null)
            {
                return false;
            }

            int nPos = digits.IndexOf('N');
            BigInteger value = nPos;
            for (int i = 0; i < digits.Length; i++)
            {
                if (i == nPos)
                {
                    continue;
                }
                int index = ProductKeyFormat.Alphabet.IndexOf(digits[i]);
                if (index < 0)
                {
                    return false;
                }
                value = value * 24 + index;
            }

            DecodedProductKey result = new DecodedProductKey();
            result.Canonical = canonical;
            result.Group = (int)(value & 0xFFFFF);
            result.Serial = (long)((value >> 20) & 0x3FFFFFFF);
            result.Checksum = (int)((value >> ChecksumShift) & ChecksumMask);
            result.Upgrade = ((value >> 113) & 1) == 1;
            result.ChecksumValid = ComputeChecksum(value) == result.Checksum;
            decoded = result;
            return true;
        }

        private static int ComputeChecksum(BigInteger value)
        {
            BigInteger mask = ((BigInteger)ChecksumMask << ChecksumShift) | ((BigInteger)1 << 114);
            BigInteger cleared = value & ~mask;
            byte[] data = ToFixedLittleEndian(cleared, 16);
            uint crc = Crc32Mpeg2(data);
            return (int)((~crc) & ChecksumMask);
        }

        private static byte[] ToFixedLittleEndian(BigInteger value, int size)
        {
            byte[] raw = value.ToByteArray();
            byte[] result = new byte[size];
            Array.Copy(raw, result, Math.Min(raw.Length, size));
            return result;
        }

        private static readonly uint[] CrcTable = BuildCrcTable();

        private static uint[] BuildCrcTable()
        {
            uint[] table = new uint[256];
            for (uint i = 0; i < 256; i++)
            {
                uint c = i << 24;
                for (int j = 0; j < 8; j++)
                {
                    c = (c & 0x80000000) != 0 ? (c << 1) ^ 0x04C11DB7 : c << 1;
                }
                table[i] = c;
            }
            return table;
        }

        private static uint Crc32Mpeg2(byte[] data)
        {
            uint crc = 0xFFFFFFFF;
            foreach (byte value in data)
            {
                crc = (crc << 8) ^ CrcTable[(byte)(((crc >> 24) ^ value) & 0xFF)];
            }
            return crc;
        }
    }
}
