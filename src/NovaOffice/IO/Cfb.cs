using System;
using System.Collections.Generic;
using System.IO;
using System.Text;

namespace NovaOffice.IO
{
    /// <summary>
    /// OLE2 / Compound File Binary（CFB）读取器。
    /// Word 97、Excel 97、PowerPoint 97 的旧版文件都是这种容器，程序自行解析，不调用 Office/WPS。
    /// </summary>
    public sealed class CfbFile
    {
        private const uint Magic = 0xE011CFD0;

        private sealed class Entry
        {
            public string Name;
            public byte Type;
            public int Start;
            public long Size;
        }

        private byte[] _data;
        private int _sectorSize = 512;
        private int _miniSectorSize = 64;
        private int _miniCutoff = 4096;
        private int[] _fat;
        private int[] _miniFat;
        private byte[] _miniStream;
        private readonly Dictionary<string, Entry> _entries = new Dictionary<string, Entry>(StringComparer.OrdinalIgnoreCase);

        public IEnumerable<string> StreamNames { get { return _entries.Keys; } }

        public static CfbFile Open(string path)
        {
            using (var fs = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
            {
                var buf = new byte[fs.Length];
                int read = 0;
                while (read < buf.Length)
                {
                    int n = fs.Read(buf, read, buf.Length - read);
                    if (n <= 0) break;
                    read += n;
                }
                if (read != buf.Length) Array.Resize(ref buf, read);
                return new CfbFile(buf);
            }
        }

        public static CfbFile FromBytes(byte[] data) { return new CfbFile(data); }

        private CfbFile(byte[] data)
        {
            _data = data;
            if (data.Length < 512) throw new InvalidDataException("文件太小，不是有效的 OLE2 文档");
            uint sig = BitConverter.ToUInt32(data, 0);
            if (sig != Magic) throw new InvalidDataException("不是 OLE2 复合文档（CFB）格式");

            ushort sectorShift = BitConverter.ToUInt16(data, 0x1E);
            ushort miniShift = BitConverter.ToUInt16(data, 0x20);
            _sectorSize = 1 << sectorShift;
            _miniSectorSize = 1 << miniShift;
            _miniCutoff = BitConverter.ToInt32(data, 0x38);

            int numFat = BitConverter.ToInt32(data, 0x2C);
            int dirStart = BitConverter.ToInt32(data, 0x30);
            int miniFatStart = BitConverter.ToInt32(data, 0x3C);
            int numMiniFat = BitConverter.ToInt32(data, 0x40);
            int difatStart = BitConverter.ToInt32(data, 0x44);
            int numDifat = BitConverter.ToInt32(data, 0x48);

            var fatSectors = new List<int>();
            int headerEntries = Math.Min(109, numFat);
            for (int i = 0; i < headerEntries; i++)
            {
                int s = BitConverter.ToInt32(data, 0x4C + i * 4);
                if (s >= 0) fatSectors.Add(s);
            }

            int difat = difatStart;
            int guard = 0;
            while (difat >= 0 && guard++ < numDifat + 8)
            {
                int off = SectorOffset(difat, _sectorSize);
                int per = _sectorSize / 4 - 1;
                for (int i = 0; i < per && fatSectors.Count < numFat; i++)
                {
                    int s = BitConverter.ToInt32(data, off + i * 4);
                    if (s < 0) continue;
                    fatSectors.Add(s);
                }
                difat = BitConverter.ToInt32(data, off + per * 4);
            }

            _fat = ReadFat(fatSectors, _sectorSize);
            _miniFat = new int[0];
            if (miniFatStart >= 0 && numMiniFat > 0)
            {
                var sectors = FollowChain(miniFatStart, _fat, _sectorSize, numMiniFat + 4);
                _miniFat = ReadFat(sectors, _sectorSize);
            }

            var dirBytes = ReadNormalChain(dirStart, -1L);
            int count = dirBytes.Length / 128;
            for (int i = 0; i < count; i++)
            {
                int off = i * 128;
                byte type = dirBytes[off + 66];
                if (type == 0) continue;
                string name = Encoding.Unicode.GetString(dirBytes, off, 64);
                int z = name.IndexOf('\0');
                if (z >= 0) name = name.Substring(0, z);
                if (string.IsNullOrEmpty(name)) name = (type == 5 ? "Root Entry" : "Entry" + i);
                long size = BitConverter.ToUInt32(dirBytes, off + 120);
                if (_sectorSize > 512)
                {
                    uint high = BitConverter.ToUInt32(dirBytes, off + 124);
                    size |= ((long)high) << 32;
                }
                _entries[name] = new Entry
                {
                    Name = name,
                    Type = type,
                    Start = BitConverter.ToInt32(dirBytes, off + 116),
                    Size = size
                };
            }

            Entry root;
            if (!_entries.TryGetValue("Root Entry", out root)) throw new InvalidDataException("CFB 缺少根目录项");
            if (root.Start >= 0 && root.Size > 0)
                _miniStream = ReadNormalChain(root.Start, root.Size);
        }

        private static int SectorOffset(int sector, int size) { return (sector + 1) * size; }

        private int[] ReadFat(List<int> sectors, int sectorSize)
        {
            var fat = new int[sectors.Count * (sectorSize / 4)];
            for (int i = 0; i < sectors.Count; i++)
            {
                int off = SectorOffset(sectors[i], sectorSize);
                if (off < 0 || off + sectorSize > _data.Length) continue;
                for (int j = 0; j < sectorSize / 4; j++)
                    fat[i * (sectorSize / 4) + j] = BitConverter.ToInt32(_data, off + j * 4);
            }
            return fat;
        }

        private List<int> FollowChain(int start, int[] table, int sectorSize, int maxSectors)
        {
            var list = new List<int>();
            var seen = new HashSet<int>();
            int cur = start;
            while (cur >= 0 && cur < table.Length && list.Count < maxSectors)
            {
                if (!seen.Add(cur)) break;
                list.Add(cur);
                cur = table[cur];
            }
            return list;
        }

        private byte[] ReadNormalChain(int start, long size)
        {
            var sectors = FollowChain(start, _fat, _sectorSize, 1 << 20);
            long total = (long)sectors.Count * _sectorSize;
            if (size >= 0 && size < total) total = size;
            var buf = new byte[total];
            long written = 0;
            foreach (var s in sectors)
            {
                int off = SectorOffset(s, _sectorSize);
                if (off < 0 || off >= _data.Length) continue;
                int n = Math.Min(_sectorSize, _data.Length - off);
                n = (int)Math.Min(n, total - written);
                if (n <= 0) break;
                Buffer.BlockCopy(_data, off, buf, (int)written, n);
                written += n;
            }
            if (written < total) Array.Resize(ref buf, (int)written);
            return buf;
        }

        private byte[] ReadMiniChain(int start, long size)
        {
            var list = new List<int>();
            var seen = new HashSet<int>();
            int cur = start;
            while (cur >= 0 && cur < _miniFat.Length && list.Count < 1 << 20)
            {
                if (!seen.Add(cur)) break;
                list.Add(cur);
                cur = _miniFat[cur];
            }
            long total = Math.Min(size, (long)list.Count * _miniSectorSize);
            if (total < 0) total = 0;
            var buf = new byte[total];
            long written = 0;
            foreach (var s in list)
            {
                long off = (long)s * _miniSectorSize;
                if (off < 0 || off >= _miniStream.Length) continue;
                int n = (int)Math.Min(_miniSectorSize, _miniStream.Length - off);
                n = (int)Math.Min(n, total - written);
                if (n <= 0) break;
                Buffer.BlockCopy(_miniStream, (int)off, buf, (int)written, n);
                written += n;
            }
            if (written < total) Array.Resize(ref buf, (int)written);
            return buf;
        }

        public bool Has(string name) { return _entries.ContainsKey(name); }

        public byte[] GetStream(string name)
        {
            Entry e;
            if (!_entries.TryGetValue(name, out e)) return null;
            if (e.Type != 2) return null;
            if (e.Size == 0) return new byte[0];
            if (e.Size < _miniCutoff && _miniStream != null)
                return ReadMiniChain(e.Start, e.Size);
            return ReadNormalChain(e.Start, e.Size);
        }

        public byte[] GetStream(params string[] names)
        {
            foreach (var n in names)
            {
                var b = GetStream(n);
                if (b != null) return b;
            }
            return null;
        }
    }
}
