// Derived from ProjectRubyRing/JMeter_Metrics_Container_Script_N_C_N_G_N_C
// New-PerfMetricsReport.ps1, 3.12.4, commit ba93ed3e03821a9c9a9de480186e622040e31c45.
using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Text;
using System.Text.RegularExpressions;

namespace JMeterLogHeap {
public class PerfLeakHistoEntry {
    public string ClassName;
    public string RawName;
    public string Module;
    public string Origin;
    public string ProgramName;
    public string PackageName;
    public long Instances;
    public long Bytes;
    public int DuplicateCount;
    public int BestRank;
}

public class PerfLeakHistoResult {
    public string Path;
    public bool Valid;
    public string Warning;
    public long TotalInstances;
    public long TotalBytes;
    public int RowCount;
    public int UniqueClassCount;
    public Dictionary<string, PerfLeakHistoEntry> ByClass;
    public List<PerfLeakHistoEntry> DuplicateClasses;
}

public class PerfLeakHprofHeader {
    public bool Valid;
    public string Version;
    public int IdSize;
    public long TimestampMs;
    public bool IsGzip;
    public string Error;
}

public class PerfLeakClassStat {
    public string ClassName;
    public string Origin;
    public string ProgramName;
    public string PackageName;
    public long Instances;
    public long ShallowBytes;
    public long RetainedBytes;
    public int DuplicateLoaders;
}

public class PerfLeakRetainer {
    public string Key;
    public string Kind;
    public string Origin;
    public string DisplayName;
    public string TargetClass;
    public string ProgramName;
    public long ShallowBytes;
    public long RetainedBytes;
    public int CollectionSize;
    public string PathToRoot;
}

public class PerfLeakCollection {
    public string Key;
    public string CollectionType;
    public string OwnerLabel;
    public string OwnerOrigin;
    public string OwnerProgram;
    public long ElementCount;
    public int InstanceCount;
    public long? RetainedBytes;
    public string PathToRoot;
}

public class PerfLeakClassLoader {
    public string LoaderClass;
    public ulong LoaderId;
    public int LoadedClasses;
    public long? RetainedBytes;
    public string SampleAppClasses;
}

public class PerfLeakHprofResult {
    public string Path;
    public bool Valid;
    public string Warning;
    public string Mode;
    public bool IsDetailedGraph;
    public bool StaticRetainersTruncated;
    public int SkippedDuplicateStaticCount;
    public int IdSize;
    public long TimestampMs;
    public long FileBytes;
    public long TotalObjects;
    public long TotalInstances;
    public long TotalArrays;
    public long TotalClasses;
    public long TotalShallowBytes;
    public long ReachableObjects;
    public long ReachableBytes;
    public Dictionary<string, PerfLeakClassStat> ByClass;
    public List<PerfLeakRetainer> StaticRetainers;
    public List<PerfLeakRetainer> TopDominators;
    public List<PerfLeakCollection> LargeCollections;
    public List<PerfLeakClassLoader> ClassLoaders;
    public Dictionary<string, int> DuplicateLoadedClasses;
    public Dictionary<string, long> ClassStaticRetained;
    public int FullReads;          // ダンプ全体を読んだ回数 (読み直しの有無の検証用)
}

// Only the displayed candidates need to cross the PowerShell boundary.
public sealed class HeapClassChange {
    public string ClassName, Origin, ProgramName;
    public long? BeforeCount, AfterCount, DeltaCount;
    public long? BeforeBytes, AfterBytes, DeltaBytes;
    public long? RetainedBytes, RetainedDeltaBytes;
    private long rank;

    private static int Compare(HeapClassChange x, HeapClassChange y) {
        int cmp = (y.Origin == "アプリ / 業務候補").CompareTo(x.Origin == "アプリ / 業務候補");
        if (cmp == 0) cmp = y.rank.CompareTo(x.rank);
        if (cmp == 0) cmp = Nullable.Compare(y.DeltaCount, x.DeltaCount);
        if (cmp == 0) cmp = StringComparer.OrdinalIgnoreCase.Compare(x.ClassName, y.ClassName);
        return cmp != 0 ? cmp : StringComparer.Ordinal.Compare(x.ClassName, y.ClassName);
    }

    private static List<HeapClassChange> SelectTop<T>(Dictionary<string,T> before, Dictionary<string,T> after,
            Func<T,string> origin, Func<T,string> program, Func<T,long> count, Func<T,long> bytes,
            Func<T,long> retained, bool graphPair) where T : class {
        const int limit = 40;
        var best = new List<HeapClassChange>(limit + 1);
        var comparer = new ChangeComparer();
        bool pair = before != null && after != null;
        // A class found only in Before cannot have a positive delta. For a single
        // capture, keep missing values null (different from zero in a valid pair).
        foreach (var item in after ?? before) {
            T previous = null;
            if (pair) before.TryGetValue(item.Key, out previous);
            else if (after == null) previous = item.Value;
            long? ac = before == null ? (long?)null : previous == null ? 0 : count(previous);
            long? ab = before == null ? (long?)null : previous == null ? 0 : bytes(previous);
            long? bc = after == null ? (long?)null : count(item.Value);
            long? bb = after == null ? (long?)null : bytes(item.Value);
            long? held = retained == null ? (long?)null : retained(item.Value);
            long? growth = graphPair ? held - (previous == null ? 0 : retained(previous)) : null;
            long rank = pair ? Math.Max((bb - ab).Value, growth.GetValueOrDefault()) : (bb ?? ab).Value;
            if (pair && rank <= 0 && bc <= ac) continue;
            var row = new HeapClassChange {
                ClassName = item.Key, Origin = origin(item.Value), ProgramName = program(item.Value),
                BeforeCount = ac, AfterCount = bc, DeltaCount = bc - ac,
                BeforeBytes = ab, AfterBytes = bb, DeltaBytes = bb - ab,
                RetainedBytes = held, RetainedDeltaBytes = growth, rank = rank
            };
            if (best.Count == limit && Compare(row, best[limit-1]) >= 0) continue;
            int pos = best.BinarySearch(row, comparer);
            best.Insert(~pos, row);
            if (best.Count > limit) best.RemoveAt(limit);
        }
        return best;
    }

    sealed class ChangeComparer : IComparer<HeapClassChange> {
        public int Compare(HeapClassChange x, HeapClassChange y) { return HeapClassChange.Compare(x, y); }
    }

    public static List<HeapClassChange> Histogram(PerfLeakHistoResult before, PerfLeakHistoResult after) {
        return SelectTop(before == null ? null : before.ByClass, after == null ? null : after.ByClass,
            x => x.Origin, x => x.ProgramName, x => x.Instances, x => x.Bytes, null, false);
    }

    public static List<HeapClassChange> Hprof(PerfLeakHprofResult before, PerfLeakHprofResult after) {
        Func<PerfLeakClassStat,long> retained = null;
        if ((after ?? before).IsDetailedGraph) retained = x => x.RetainedBytes;
        return SelectTop(before == null ? null : before.ByClass, after == null ? null : after.ByClass,
            x => x.Origin, x => x.ProgramName, x => x.Instances, x => x.ShallowBytes, retained,
            before != null && after != null && before.IsDetailedGraph && after.IsDetailedGraph);
    }
}

public static class PerfLeakAnalyzer {
    static readonly Regex HistoHeaderRe = new Regex(@"^\s*num\s+#instances\s+#bytes\b", RegexOptions.Compiled);
    static readonly Regex HistoRowRe = new Regex(@"^\s*(\d+):\s+(\d+)\s+(\d+)\s+(\S+)(?:\s+\(([^)]+)\))?\s*$", RegexOptions.Compiled);
    static readonly Regex HistoTotalRe = new Regex(@"^\s*Total\s+(\d+)\s+(\d+)\s*$", RegexOptions.Compiled);

    static readonly string[] JdkPrefixes = new string[] {
        "java.", "javax.", "jdk.", "sun.", "com.sun.", "org.ietf.", "org.omg.", "org.w3c.", "org.xml."
    };

    static readonly string[] MiddlewarePrefixes = new string[] {
        "org.jboss.", "org.wildfly.", "io.undertow.", "org.xnio.", "org.hibernate.",
        "jakarta.", "org.apache.", "com.fasterxml.", "org.springframework.",
        "com.mysql.", "org.mariadb.", "org.postgresql.", "oracle.jdbc.", "oracle.",
        "io.netty.", "org.slf4j.", "ch.qos.logback.", "com.google.",
        "software.amazon.", "com.amazonaws.", "org.infinispan.", "com.arjuna.",
        "org.picketbox.", "org.eclipse.", "net.bytebuddy.", "javassist.",
        "org.yaml.", "com.zaxxer.", "io.smallrye.", "org.jgroups.",
        "org.antlr.", "org.dom4j.", "org.codehaus.", "org.objectweb.",
        "org.bouncycastle.", "io.micrometer.", "io.opentelemetry.",
        "org.junit.", "com.redhat.", "io.vertx.", "org.keycloak.",
        "org.quartz.", "org.glassfish.", "org.json.", "org.reactivestreams.",
        "reactor.", "kotlin.", "scala.", "groovy.", "com.ibm.", "org.jdom.",
        "org.jaxen.", "org.joda.", "org.mapstruct.", "org.mybatis.", "org.ehcache.",
        "net.sf.", "org.h2.", "org.hsqldb.", "com.microsoft.sqlserver.", "com.mchange.",
        "io.grpc.", "io.swagger.", "io.github.", "org.snakeyaml."
    };

    public static string DecodeClassName(string raw) {
        if (string.IsNullOrEmpty(raw)) return "(unknown)";
        int dims = 0;
        while (dims < raw.Length && raw[dims] == '[') dims++;
        string body = raw.Substring(dims);
        if (dims > 0) {
            if (body.Length == 1) {
                switch (body[0]) {
                    case 'B': body = "byte"; break;
                    case 'C': body = "char"; break;
                    case 'D': body = "double"; break;
                    case 'F': body = "float"; break;
                    case 'I': body = "int"; break;
                    case 'J': body = "long"; break;
                    case 'S': body = "short"; break;
                    case 'Z': body = "boolean"; break;
                }
            } else if (body.Length > 2 && body[0] == 'L' && body[body.Length - 1] == ';') {
                body = body.Substring(1, body.Length - 2);
            }
        }
        int lamIdx = body.IndexOf("$$Lambda/", StringComparison.Ordinal);
        if (lamIdx < 0) lamIdx = body.IndexOf("/0x", StringComparison.Ordinal);
        if (lamIdx > 0) {
            body = body.Substring(0, lamIdx).Replace('/', '.') + body.Substring(lamIdx);
        } else {
            body = body.Replace('/', '.');
        }
        if (dims == 0) return body;
        StringBuilder sb = new StringBuilder(body.Length + dims * 2);
        sb.Append(body);
        for (int i = 0; i < dims; i++) sb.Append("[]");
        return sb.ToString();
    }

    static string StripArrays(string decoded) {
        if (string.IsNullOrEmpty(decoded)) return "";
        int end = decoded.Length;
        while (end >= 2 && decoded[end - 2] == '[' && decoded[end - 1] == ']') end -= 2;
        return decoded.Substring(0, end);
    }

    static bool IsPrimitiveName(string baseName) {
        return baseName == "byte" || baseName == "char" || baseName == "double" || baseName == "float"
            || baseName == "int" || baseName == "long" || baseName == "short" || baseName == "boolean";
    }

    public static string ExtractProgramName(string decoded) {
        string b = StripArrays(decoded);
        if (string.IsNullOrEmpty(b)) return "(unknown)";
        if (IsPrimitiveName(b)) return b + "[]";
        int lamIdx = b.IndexOf("$$", StringComparison.Ordinal);
        if (lamIdx > 0) b = b.Substring(0, lamIdx);
        int hiddenIdx = b.IndexOf("/0x", StringComparison.Ordinal);
        if (hiddenIdx > 0) b = b.Substring(0, hiddenIdx);
        int innerIdx = b.IndexOf('$');
        if (innerIdx > 0) b = b.Substring(0, innerIdx);
        return b;
    }

    public static string ExtractPackageName(string decoded) {
        string prog = ExtractProgramName(decoded);
        if (prog.EndsWith("[]", StringComparison.Ordinal)) return "(primitive)";
        int dot = prog.LastIndexOf('.');
        if (dot <= 0) return "(default)";
        return prog.Substring(0, dot);
    }

    public static string ClassifyOrigin(string decoded, string module) {
        string b = StripArrays(decoded);
        if (string.IsNullOrEmpty(b) || IsPrimitiveName(b)) return "JDK / 配列";
        if (!string.IsNullOrEmpty(module)) {
            if (module.StartsWith("java.", StringComparison.Ordinal) || module.StartsWith("jdk.", StringComparison.Ordinal) || module.StartsWith("javafx.", StringComparison.Ordinal)) {
                return "JDK / 配列";
            }
        }
        for (int i = 0; i < JdkPrefixes.Length; i++) {
            if (b.StartsWith(JdkPrefixes[i], StringComparison.Ordinal)) return "JDK / 配列";
        }
        for (int i = 0; i < MiddlewarePrefixes.Length; i++) {
            if (b.StartsWith(MiddlewarePrefixes[i], StringComparison.Ordinal)) return "ミドルウェア / ライブラリ";
        }
        return "アプリ / 業務候補";
    }

    public static bool IsHistogramFile(string path) {
        try {
            using (StreamReader sr = new StreamReader(path, Encoding.UTF8, true)) {
                string line;
                int seen = 0;
                while ((line = sr.ReadLine()) != null && seen < 35) {
                    seen++;
                    if (HistoHeaderRe.IsMatch(line)) { return true; }
                    Match m = HistoRowRe.Match(line);
                    if (m.Success) {
                        if (m.Groups[1].Value == "1") return true;
                    }
                }
            }
        } catch { }
        return false;
    }

    public static bool IsHistogramStream(Stream stream) {
        try {
            using (StreamReader sr = new StreamReader(stream, Encoding.UTF8, true, 4096, true)) {
                string line;
                int seen = 0;
                while ((line = sr.ReadLine()) != null && seen < 35) {
                    seen++;
                    if (HistoHeaderRe.IsMatch(line)) { return true; }
                    Match m = HistoRowRe.Match(line);
                    if (m.Success) {
                        if (m.Groups[1].Value == "1") return true;
                    }
                }
            }
        } catch { }
        return false;
    }

    static readonly Regex HistoPreambleRe = new Regex(@"^\s*\d+:\s*$", RegexOptions.Compiled);
    static readonly Regex HistoSeparatorRe = new Regex(@"^\s*-+\s*$", RegexOptions.Compiled);

    public static PerfLeakHistoResult ParseHistogram(string path) {
        return ParseHistogram(path, null);
    }

    public static PerfLeakHistoResult ParseHistogram(string path, byte[] content) {
        PerfLeakHistoResult res = new PerfLeakHistoResult();
        res.Path = path;
        res.Valid = false;
        res.Warning = "";
        res.ByClass = new Dictionary<string, PerfLeakHistoEntry>(StringComparer.Ordinal);
        res.DuplicateClasses = new List<PerfLeakHistoEntry>();
        try {
            bool sawTotal = false;
            bool sawHeader = false;
            bool sawSeparator = false;
            bool sawPid = false;
            long sumInst = 0;
            long sumBytes = 0;
            using (StreamReader sr = new StreamReader(OpenCapture(path, content), Encoding.UTF8, true)) {
                string line;
                while ((line = sr.ReadLine()) != null) {
                    if (string.IsNullOrWhiteSpace(line)) continue;
                    if (sawTotal) throw new InvalidDataException("Total 行の後にデータがあります。");
                    if (!sawHeader && !sawPid && HistoPreambleRe.IsMatch(line)) { sawPid = true; continue; }
                    if (!sawHeader && HistoHeaderRe.IsMatch(line)) { sawHeader = true; continue; }
                    if (sawHeader && !sawSeparator && HistoSeparatorRe.IsMatch(line)) { sawSeparator = true; continue; }
                    if (!sawHeader || !sawSeparator) throw new InvalidDataException("ヒストグラムのヘッダーまたは区切り行が不正です。");
                    Match m = HistoRowRe.Match(line);
                    if (m.Success) {
                        int rank;
                        long inst;
                        long bytes;
                        if (!int.TryParse(m.Groups[1].Value, NumberStyles.None, CultureInfo.InvariantCulture, out rank)
                                || rank != res.RowCount + 1
                                || !long.TryParse(m.Groups[2].Value, NumberStyles.None, CultureInfo.InvariantCulture, out inst) || inst <= 0
                                || !long.TryParse(m.Groups[3].Value, NumberStyles.None, CultureInfo.InvariantCulture, out bytes) || bytes <= 0)
                            throw new InvalidDataException("順位・インスタンス数・バイト数が不正です。");
                        string raw = m.Groups[4].Value;
                        string mod = m.Groups[5].Success ? m.Groups[5].Value.Trim() : "";
                        string dec = DecodeClassName(raw);
                        res.RowCount++;
                        checked { sumInst += inst; sumBytes += bytes; }
                        PerfLeakHistoEntry ent;
                        if (res.ByClass.TryGetValue(dec, out ent)) {
                            ent.Instances += inst;
                            ent.Bytes += bytes;
                            ent.DuplicateCount++;
                            if (rank < ent.BestRank) ent.BestRank = rank;
                            if (string.IsNullOrEmpty(ent.Module) && !string.IsNullOrEmpty(mod)) {
                                ent.Module = mod;
                                ent.Origin = ClassifyOrigin(dec, ent.Module);
                            }
                        } else {
                            ent = new PerfLeakHistoEntry();
                            ent.ClassName = dec;
                            ent.RawName = raw;
                            ent.Module = mod;
                            ent.Origin = ClassifyOrigin(dec, mod);
                            ent.ProgramName = ExtractProgramName(dec);
                            ent.PackageName = ExtractPackageName(dec);
                            ent.Instances = inst;
                            ent.Bytes = bytes;
                            ent.DuplicateCount = 1;
                            ent.BestRank = rank;
                            res.ByClass[dec] = ent;
                        }
                        continue;
                    }
                    Match tm = HistoTotalRe.Match(line);
                    if (tm.Success) {
                        long ti, tb;
                        if (long.TryParse(tm.Groups[1].Value, NumberStyles.Integer, CultureInfo.InvariantCulture, out ti) &&
                            long.TryParse(tm.Groups[2].Value, NumberStyles.Integer, CultureInfo.InvariantCulture, out tb)) {
                            res.TotalInstances = ti;
                            res.TotalBytes = tb;
                            sawTotal = true;
                            continue;
                        }
                    }
                    throw new InvalidDataException("ヒストグラムのデータ行または Total 行が不正です。");
                }
            }
            if (res.RowCount == 0) {
                res.Warning = "GC.class_histogram 形式の行が見つかりませんでした。";
                return res;
            }
            if (!sawTotal) {
                res.Warning = "Total 行が見つかりませんでした（途中切断）。解析・比較には使用しません。";
                return res;
            }
            if (res.TotalInstances != sumInst || res.TotalBytes != sumBytes) {
                res.Warning = "Total 行がクラス行の合計と一致しません。解析・比較には使用しません。";
                return res;
            }
            res.UniqueClassCount = res.ByClass.Count;
            foreach (KeyValuePair<string, PerfLeakHistoEntry> kv in res.ByClass) {
                if (kv.Value.DuplicateCount > 1) res.DuplicateClasses.Add(kv.Value);
            }
            res.Valid = true;
        } catch (Exception ex) {
            res.Warning = "ヒストグラムの読み込みに失敗しました: " + ex.Message;
        }
        return res;
    }

    sealed class FastReader : IDisposable {
        readonly Stream _s;
        readonly byte[] _buf;
        int _pos;
        int _len;
        public long BytesRead;
        private static readonly uint[] CrcTable = MakeCrcTable();
        internal static uint[] SharedCrcTable { get { return CrcTable; } }
        private static uint[] MakeCrcTable() {
            uint[] table = new uint[256];
            for (uint i = 0; i < 256; i++) {
                uint c = i;
                for (int bit = 0; bit < 8; bit++) c = (c >> 1) ^ ((c & 1) != 0 ? 0xedb88320U : 0);
                table[i] = c;
            }
            return table;
        }
        public void BeginGzipVerification(string path, byte[] content) {
            // MultiMemberGzipStream verifies every member's header, CRC32, ISIZE, and EOF.
        }
        public void CheckGzipTrailer() {
            MultiMemberGzipStream mgz = _s as MultiMemberGzipStream;
            if (mgz != null) mgz.VerifyCompleted();
        }

        public FastReader(Stream s, int bufSize) {
            _s = s;
            _buf = new byte[bufSize];
            _pos = 0;
            _len = 0;
            BytesRead = 0;
        }

        const long MaxBytes = 12L * 1024L * 1024L * 1024L;
        bool Fill() {
            _pos = 0;
            _len = _s.Read(_buf, 0, _buf.Length);
            if (_len > MaxBytes - BytesRead)
                throw new InvalidDataException("HPROF の展開後サイズが処理上限 (12 GiB) を超えました");
            return _len > 0;
        }

        public int ReadU1OrEof() {
            if (_pos >= _len && !Fill()) return -1;
            BytesRead++;
            return _buf[_pos++];
        }

        public byte ReadU1() {
            if (_pos >= _len && !Fill()) throw new EndOfStreamException();
            BytesRead++;
            return _buf[_pos++];
        }

        public ushort ReadU2() {
            int b1 = ReadU1();
            int b2 = ReadU1();
            return (ushort)((b1 << 8) | b2);
        }

        public uint ReadU4() {
            if (_pos + 4 <= _len) {
                int p = _pos;
                _pos += 4;
                BytesRead += 4;
                return ((uint)_buf[p] << 24) | ((uint)_buf[p + 1] << 16) | ((uint)_buf[p + 2] << 8) | (uint)_buf[p + 3];
            }
            uint b1 = ReadU1();
            uint b2 = ReadU1();
            uint b3 = ReadU1();
            uint b4 = ReadU1();
            return (b1 << 24) | (b2 << 16) | (b3 << 8) | b4;
        }

        public ulong ReadU8() {
            uint hi = ReadU4();
            uint lo = ReadU4();
            return ((ulong)hi << 32) | (ulong)lo;
        }

        public ulong ReadId(int idSize) {
            return idSize == 8 ? ReadU8() : (ulong)ReadU4();
        }

        public void ReadExact(byte[] dst, int offset, int count) {
            int rem = count;
            int off = offset;
            while (rem > 0) {
                int avail = _len - _pos;
                if (avail <= 0) {
                    if (!Fill()) throw new EndOfStreamException();
                    avail = _len;
                }
                int take = avail < rem ? avail : rem;
                Buffer.BlockCopy(_buf, _pos, dst, off, take);
                _pos += take;
                off += take;
                rem -= take;
                BytesRead += take;
            }
        }

        public void Skip(long count) {
            if (count <= 0) return;
            // Skip can bypass Fill for both seekable input and compressed payloads.
            if (count > MaxBytes - BytesRead)
                throw new InvalidDataException("HPROF の展開後サイズが処理上限 (12 GiB) を超えました");
            long rem = count;
            int avail = _len - _pos;
            if (avail > 0) {
                if (rem <= avail) {
                    _pos += (int)rem;
                    BytesRead += rem;
                    return;
                }
                _pos = _len;
                BytesRead += avail;
                rem -= avail;
            }
            if (_s.CanSeek) {
                long cur = _s.Position;
                long end = _s.Length;
                if (cur + rem > end) throw new EndOfStreamException();
                _s.Seek(rem, SeekOrigin.Current);
                BytesRead += rem;
                return;
            }
            while (rem > 0) {
                int want = rem > _buf.Length ? _buf.Length : (int)rem;
                int n = _s.Read(_buf, 0, want);
                if (n <= 0) throw new EndOfStreamException();
                BytesRead += n;
                rem -= n;
            }
        }

        public string ReadNullTerminatedAscii(int maxLen) {
            StringBuilder sb = new StringBuilder(32);
            for (int i = 0; i < maxLen; i++) {
                int c = ReadU1OrEof();
                if (c < 0) throw new EndOfStreamException();
                if (c == 0) return sb.ToString();
                sb.Append((char)c);
            }
            throw new InvalidDataException("HPROF ヘッダー文字列に終端 NUL がありません");
        }

        public void Dispose() {
            _s.Dispose();
        }
    }

    // Multi-member RFC 1952 gzip decompressor over a seekable stream.
    // Needed on Windows PowerShell 5.1 (.NET Framework 4.x), where GZipStream stops after the first member
    // (jcmd GC.heap_dump -gz emits one gzip member per HotSpot block).
    public sealed class MultiMemberGzipStream : Stream {
        private sealed class BoundedChunkStream : Stream {
            private readonly Stream _inner;
            private readonly long[] _hist = new long[4];
            private int _histCount;
            public long CurrentPos;
            public long SafeBackPos {
                get {
                    if (_histCount == 0) return CurrentPos;
                    return _hist[0];
                }
            }
            public BoundedChunkStream(Stream inner, long startPos) {
                _inner = inner;
                CurrentPos = startPos;
                _hist[0] = startPos;
                _histCount = 1;
            }
            public override bool CanRead { get { return true; } }
            public override bool CanSeek { get { return false; } }
            public override bool CanWrite { get { return false; } }
            public override long Length { get { throw new NotSupportedException(); } }
            public override long Position {
                get { return CurrentPos; }
                set { throw new NotSupportedException(); }
            }
            public override int Read(byte[] buffer, int offset, int count) {
                int cap = count > 8192 ? 8192 : count;
                if (_histCount < _hist.Length) {
                    _hist[_histCount++] = CurrentPos;
                } else {
                    _hist[0] = _hist[1];
                    _hist[1] = _hist[2];
                    _hist[2] = _hist[3];
                    _hist[3] = CurrentPos;
                }
                int n = _inner.Read(buffer, offset, cap);
                if (n > 0) CurrentPos += n;
                return n;
            }
            public override void Flush() { }
            public override long Seek(long offset, SeekOrigin origin) { throw new NotSupportedException(); }
            public override void SetLength(long value) { throw new NotSupportedException(); }
            public override void Write(byte[] buffer, int offset, int count) { throw new NotSupportedException(); }
        }

        private readonly Stream _input;
        private readonly bool _leaveOpen;
        private BoundedChunkStream _chunk;
        private DeflateStream _deflate;
        private long _deflateStart;
        private uint _memberCrc;
        private uint _memberSize;
        private bool _eof;
        private bool _disposed;
        private byte[] _scanBuf;

        public MultiMemberGzipStream(Stream seekableInput, bool leaveOpen) {
            if (seekableInput == null) throw new ArgumentNullException("seekableInput");
            if (!seekableInput.CanSeek) throw new ArgumentException("Stream must be seekable.", "seekableInput");
            _input = seekableInput;
            _leaveOpen = leaveOpen;
            OpenNextMember();
        }

        private static uint UpdateCrcBytes(uint crc, byte[] data, int offset, int count) {
            uint[] table = FastReader.SharedCrcTable;
            uint c = crc;
            int end = offset + count;
            for (int i = offset; i < end; i++) c = (c >> 8) ^ table[(c ^ data[i]) & 255];
            return c;
        }

        private int ReadByteStrict(ref uint headerCrc, bool trackCrc) {
            int b = _input.ReadByte();
            if (b < 0) throw new InvalidDataException("gzip ヘッダーが途中で切れています");
            if (trackCrc) headerCrc = (headerCrc >> 8) ^ FastReader.SharedCrcTable[(headerCrc ^ (uint)b) & 255];
            return b;
        }

        private void OpenNextMember() {
            if (_input.Length - _input.Position < 18)
                throw new InvalidDataException("gzip トレーラーがありません");
            byte[] h = new byte[10];
            int got = 0;
            while (got < 10) {
                int r = _input.Read(h, got, 10 - got);
                if (r <= 0) throw new InvalidDataException("gzip ヘッダーが途中で切れています");
                got += r;
            }
            if (h[0] != 0x1F || h[1] != 0x8B || h[2] != 0x08 || (h[3] & 0xE0) != 0)
                throw new InvalidDataException("gzip ヘッダー形式ではありません");
            int flags = h[3];
            bool hasHcrc = (flags & 0x02) != 0;
            uint hcrc = hasHcrc ? UpdateCrcBytes(0xffffffffU, h, 0, 10) : 0xffffffffU;
            if ((flags & 0x04) != 0) {
                int lo = ReadByteStrict(ref hcrc, hasHcrc);
                int hi = ReadByteStrict(ref hcrc, hasHcrc);
                int xlen = lo | (hi << 8);
                if (hasHcrc) {
                    for (int i = 0; i < xlen; i++) ReadByteStrict(ref hcrc, true);
                } else {
                    if (_input.Position + xlen > _input.Length)
                        throw new InvalidDataException("gzip ヘッダーが途中で切れています");
                    _input.Seek(xlen, SeekOrigin.Current);
                }
            }
            if ((flags & 0x08) != 0) {
                int n = 0;
                while (ReadByteStrict(ref hcrc, hasHcrc) != 0) {
                    if (++n > 4096) throw new InvalidDataException("gzip 名前が長すぎます");
                }
            }
            if ((flags & 0x10) != 0) {
                int n = 0;
                while (ReadByteStrict(ref hcrc, hasHcrc) != 0) {
                    if (++n > 4096) throw new InvalidDataException("gzip コメントが長すぎます");
                }
            }
            if (hasHcrc) {
                int lo = _input.ReadByte();
                int hi = _input.ReadByte();
                if (lo < 0 || hi < 0) throw new InvalidDataException("gzip ヘッダーが途中で切れています");
                ushort expectedHcrc = (ushort)(lo | (hi << 8));
                ushort actualHcrc = (ushort)((hcrc ^ 0xffffffffU) & 0xFFFFU);
                if (expectedHcrc != actualHcrc)
                    throw new InvalidDataException("gzip ヘッダーの CRC が一致しません");
            }
            _deflateStart = _input.Position;
            _memberCrc = 0xffffffffU;
            _memberSize = 0;
            _chunk = new BoundedChunkStream(_input, _deflateStart);
            _deflate = new DeflateStream(_chunk, CompressionMode.Decompress, true);
        }

        private bool FinishMemberAndAdvance() {
            if (_deflate != null) {
                _deflate.Dispose();
                _deflate = null;
            }
            uint expectedCrc = _memberCrc ^ 0xffffffffU;
            uint expectedSize = _memberSize;
            byte[] trailer = new byte[8];
            trailer[0] = (byte)(expectedCrc & 0xFF);
            trailer[1] = (byte)((expectedCrc >> 8) & 0xFF);
            trailer[2] = (byte)((expectedCrc >> 16) & 0xFF);
            trailer[3] = (byte)((expectedCrc >> 24) & 0xFF);
            trailer[4] = (byte)(expectedSize & 0xFF);
            trailer[5] = (byte)((expectedSize >> 8) & 0xFF);
            trailer[6] = (byte)((expectedSize >> 16) & 0xFF);
            trailer[7] = (byte)((expectedSize >> 24) & 0xFF);

            long winStart = _chunk.SafeBackPos - 8;
            if (winStart < _deflateStart) winStart = _deflateStart;
            long winEnd = _chunk.CurrentPos + 16;
            if (winEnd > _input.Length) winEnd = _input.Length;
            int winLen = (int)(winEnd - winStart);
            if (winLen < 8)
                throw new InvalidDataException("gzip トレーラーがありません");
            if (_scanBuf == null || _scanBuf.Length < winLen) _scanBuf = new byte[Math.Max(winLen, 40960)];
            _input.Position = winStart;
            int loaded = 0;
            while (loaded < winLen) {
                int r = _input.Read(_scanBuf, loaded, winLen - loaded);
                if (r <= 0) break;
                loaded += r;
            }
            long matchedNext = -1;
            int maxIdx = loaded - 8;
            for (int i = 0; i <= maxIdx; i++) {
                if (_scanBuf[i] != trailer[0] || _scanBuf[i + 1] != trailer[1] ||
                    _scanBuf[i + 2] != trailer[2] || _scanBuf[i + 3] != trailer[3] ||
                    _scanBuf[i + 4] != trailer[4] || _scanBuf[i + 5] != trailer[5] ||
                    _scanBuf[i + 6] != trailer[6] || _scanBuf[i + 7] != trailer[7]) continue;
                long nextPos = winStart + i + 8;
                if (nextPos == _input.Length) {
                    matchedNext = nextPos;
                    break;
                }
                if (nextPos + 18 <= _input.Length && i + 11 < loaded &&
                    _scanBuf[i + 8] == 0x1F && _scanBuf[i + 9] == 0x8B &&
                    _scanBuf[i + 10] == 0x08 && (_scanBuf[i + 11] & 0xE0) == 0) {
                    matchedNext = nextPos;
                    break;
                }
            }
            if (matchedNext < 0)
                throw new InvalidDataException("gzip トレーラーの CRC/サイズが一致しません");
            _input.Position = matchedNext;
            if (matchedNext >= _input.Length) {
                _eof = true;
                return false;
            }
            OpenNextMember();
            return true;
        }

        public void VerifyCompleted() {
            if (_eof) return;
            byte[] probe = new byte[1];
            int n = Read(probe, 0, 1);
            if (n > 0 || !_eof)
                throw new InvalidDataException("gzip ストリームの終端に未読データが残っています");
        }

        public override bool CanRead { get { return true; } }
        public override bool CanSeek { get { return false; } }
        public override bool CanWrite { get { return false; } }
        public override long Length { get { throw new NotSupportedException(); } }
        public override long Position {
            get { throw new NotSupportedException(); }
            set { throw new NotSupportedException(); }
        }
        public override int Read(byte[] buffer, int offset, int count) {
            if (_disposed) throw new ObjectDisposedException("MultiMemberGzipStream");
            if (count == 0 || _eof) return 0;
            while (_deflate != null) {
                int n = _deflate.Read(buffer, offset, count);
                if (n > 0) {
                    _memberCrc = UpdateCrcBytes(_memberCrc, buffer, offset, n);
                    _memberSize = unchecked(_memberSize + (uint)n);
                    return n;
                }
                if (!FinishMemberAndAdvance()) return 0;
            }
            return 0;
        }
        public override void Flush() { }
        public override long Seek(long offset, SeekOrigin origin) { throw new NotSupportedException(); }
        public override void SetLength(long value) { throw new NotSupportedException(); }
        public override void Write(byte[] buffer, int offset, int count) { throw new NotSupportedException(); }
        protected override void Dispose(bool disposing) {
            if (!_disposed && disposing) {
                _disposed = true;
                if (_deflate != null) { _deflate.Dispose(); _deflate = null; }
                if (!_leaveOpen) _input.Dispose();
            }
            base.Dispose(disposing);
        }
    }

    public static Stream OpenGzipStream(Stream seekableInput, bool leaveOpen) {
        return new MultiMemberGzipStream(seekableInput, leaveOpen);
    }

    // Each analysis pass needs an independent cursor, including the gzip trailer check.
    static Stream OpenCapture(string path, byte[] content) {
        if (content != null) return new MemoryStream(content, false);
        return new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read, 262144, FileOptions.SequentialScan);
    }

    static Stream OpenHprofStream(string path, byte[] content, out bool isGzip) {
        Stream input = OpenCapture(path, content);
        try {
            isGzip = input.ReadByte() == 0x1F && input.ReadByte() == 0x8B;
            input.Position = 0;
            if (isGzip) return new MultiMemberGzipStream(input, false);
            return input;
        } catch {
            input.Dispose();
            throw;
        }
    }

    static int HprofTypeSize(byte t, int idSize) {
        switch (t) {
            case 2: return idSize;
            case 4: case 8: return 1;
            case 5: case 9: return 2;
            case 6: case 10: return 4;
            case 7: case 11: return 8;
            default: return idSize;
        }
    }

    static int HeapFieldSize(byte t, int idSize, int refBytes) {
        switch (t) {
            case 2: return refBytes; // in-heap reference size (4 with compressed oops, idSize without)
            case 4: case 8: return 1;
            case 5: case 9: return 2;
            case 6: case 10: return 4;
            case 7: case 11: return 8;
            default: return 4;
        }
    }

    static string PrimArrayName(byte elemType) {
        switch (elemType) {
            case 4: return "boolean[]";
            case 5: return "char[]";
            case 6: return "float[]";
            case 7: return "double[]";
            case 8: return "byte[]";
            case 9: return "short[]";
            case 10: return "int[]";
            case 11: return "long[]";
            default: return "byte[]";
        }
    }

    public static PerfLeakHprofHeader ReadHprofHeader(string path) {
        return ReadHprofHeader(path, null);
    }

    public static PerfLeakHprofHeader ReadHprofHeader(string path, byte[] content) {
        PerfLeakHprofHeader h = new PerfLeakHprofHeader();
        h.Valid = false;
        h.Error = "";
        try {
            bool gz;
            using (FastReader r = new FastReader(OpenHprofStream(path, content, out gz), 4096)) {
                h.IsGzip = gz;
                string ver = r.ReadNullTerminatedAscii(64);
                if (!ver.StartsWith("JAVA PROFILE 1.0.", StringComparison.Ordinal)) {
                    h.Error = "HPROF ヘッダー形式ではありません: " + ver;
                    return h;
                }
                int idSize = (int)r.ReadU4();
                if (idSize != 4 && idSize != 8) {
                    h.Error = "未対応の ID サイズ: " + idSize;
                    return h;
                }
                long tsMs = (long)r.ReadU8();
                h.Version = ver;
                h.IdSize = idSize;
                h.TimestampMs = tsMs;
                h.Valid = true;
            }
        } catch (Exception ex) {
            h.Error = ex.Message;
        }
        return h;
    }

    sealed class FieldDesc {
        public ulong NameId;
        public byte Type;
    }

    sealed class StaticRef {
        public ulong ClassId;
        public ulong NameId;
        public ulong TargetId;
    }

    sealed class ClassDef {
        public ulong ClassId;
        public ulong SuperClassId;
        public ulong ClassLoaderId;
        public uint RawInstanceSize;
        public int ClassIdx;
        public string DecodedName;
        public string Origin;
        public string ProgramName;
        public string PackageName;
        public List<FieldDesc> OwnFields;
        public int HeapShallowSize;
        public int[] RefOffsets;
        public int[] RefFieldNameIds;
        public bool[] RefIsWeak;
        public int ColSizeOffset;
        public bool ColSizeIsLong;
        public int ColArrayOffset;
        public int ColCellsOffset;
        public bool IsCollection;
        public bool IsCounterCell;
        public int CounterCellValueOffset;
        public bool IsClassLoaderClass;
    }

    sealed class RootEntry {
        public ulong ObjId;
        public byte Kind;
    }

    sealed class ULongIntMap {
        ulong[] _keys;
        int[] _vals;
        byte[] _used;
        int _mask;
        int _count;

        public ULongIntMap(int expectedCount) {
            int cap = 1024;
            long target = (long)expectedCount * 2L;
            if (target < 1024) target = 1024;
            while (cap < target && cap < 134217728) cap <<= 1;
            _keys = new ulong[cap];
            _vals = new int[cap];
            _used = new byte[cap];
            _mask = cap - 1;
        }

        static int Hash(ulong k) {
            k ^= k >> 33;
            k *= 0xff51afd7ed558ccdUL;
            k ^= k >> 33;
            k *= 0xc4ceb9fe1a85ec53UL;
            k ^= k >> 33;
            return (int)k;
        }

        public bool TryAdd(ulong key, int val) {
            if (_count >= _mask) throw new InvalidOperationException("オブジェクト ID マップの容量上限に達しました。");
            int slot = Hash(key) & _mask;
            while (_used[slot] != 0) {
                if (_keys[slot] == key) return false;
                slot = (slot + 1) & _mask;
            }
            _used[slot] = 1;
            _keys[slot] = key;
            _vals[slot] = val;
            _count++;
            return true;
        }

        public int GetOrDefault(ulong key, int defVal) {
            int slot = Hash(key) & _mask;
            while (_used[slot] != 0) {
                if (_keys[slot] == key) return _vals[slot];
                slot = (slot + 1) & _mask;
            }
            return defVal;
        }
    }

    struct ChmPending {
        public int Node;
        public ulong ObjId;
        public long BaseCount;
        public ulong CellsArrayId;
    }

    static bool IsCollectionClassName(string name, out string sizeFieldName, out bool isLong, out string arrayFieldName, out string cellsFieldName) {
        sizeFieldName = null;
        isLong = false;
        arrayFieldName = null;
        cellsFieldName = null;
        switch (name) {
            case "java.util.HashMap":
            case "java.util.LinkedHashMap":
            case "java.util.WeakHashMap":
            case "java.util.IdentityHashMap":
            case "java.util.TreeMap":
            case "java.util.ArrayList":
            case "java.util.LinkedList":
            case "java.util.PriorityQueue":
                sizeFieldName = "size";
                return true;
            case "java.util.concurrent.CopyOnWriteArrayList":
                arrayFieldName = "array";
                return true;
            case "java.util.Vector":
            case "java.util.Stack":
                sizeFieldName = "elementCount";
                return true;
            case "java.util.Hashtable":
                sizeFieldName = "count";
                return true;
            case "java.util.concurrent.ConcurrentHashMap":
                sizeFieldName = "baseCount";
                isLong = true;
                cellsFieldName = "counterCells";
                return true;
            default:
                return false;
        }
    }

    static int ReadBigEndianI4(byte[] buf, int off) {
        return (buf[off] << 24) | (buf[off + 1] << 16) | (buf[off + 2] << 8) | buf[off + 3];
    }

    static long ReadBigEndianI8(byte[] buf, int off) {
        uint hi = (uint)ReadBigEndianI4(buf, off);
        uint lo = (uint)ReadBigEndianI4(buf, off + 4);
        return (long)(((ulong)hi << 32) | (ulong)lo);
    }

    static ulong ReadBigEndianId(byte[] buf, int off, int idSize) {
        if (idSize == 8) return (ulong)ReadBigEndianI8(buf, off);
        return (ulong)(uint)ReadBigEndianI4(buf, off);
    }

    static bool IsInfraStaticClass(string clsName) {
        if (string.IsNullOrEmpty(clsName)) return true;
        return clsName.StartsWith("jdk.internal.loader.", StringComparison.Ordinal)
            || clsName.StartsWith("java.lang.ClassLoader", StringComparison.Ordinal)
            || clsName.StartsWith("java.lang.Module", StringComparison.Ordinal)
            || clsName.StartsWith("java.lang.ThreadGroup", StringComparison.Ordinal)
            || clsName.StartsWith("jdk.internal.module.", StringComparison.Ordinal)
            || clsName.StartsWith("java.lang.ref.Finalizer", StringComparison.Ordinal);
    }

    static bool IsInfraTargetClass(string clsName) {
        if (string.IsNullOrEmpty(clsName)) return true;
        return clsName == "java.lang.Class"
            || clsName == "java.lang.Module"
            || clsName == "java.lang.ModuleLayer"
            || clsName == "java.lang.ThreadGroup"
            || clsName.EndsWith("ClassLoader", StringComparison.Ordinal);
    }

    static int RootPriority(byte kind) {
        switch (kind) {
            case 0x05: return 0; // STICKY_CLASS
            case 0x08: return 1; // THREAD_OBJ
            case 0x03: return 2; // JAVA_FRAME
            case 0x01: return 3; // JNI_GLOBAL
            case 0x02: return 4; // JNI_LOCAL
            case 0x06: return 5; // THREAD_BLOCK
            case 0x07: return 6; // MONITOR_USED
            case 0x04: return 7; // NATIVE_STACK
            default: return 8;
        }
    }

    static string RootKindLabel(byte kind) {
        switch (kind) {
            case 0x05: return "[Static/SystemClass]";
            case 0x08: return "[Thread]";
            case 0x03: return "[JavaFrame]";
            case 0x01: return "[JNI Global]";
            case 0x02: return "[JNI Local]";
            case 0x06: return "[ThreadBlock]";
            case 0x07: return "[Monitor]";
            case 0x04: return "[NativeStack]";
            default: return "[GC Root]";
        }
    }

    const string UnknownClassName = "(unknown)";

    // Lengauer-Tarjan の eval。v から、つないだ木の根までの間で、半支配節点が最も小さい頂点を返す (経路を縮めながらたどる。再帰は使わない)
    static int MinSemiVertex(int v, int[] ancestor, int[] minLabel, int[] semi, int[] stack, ref long work) {
        if (ancestor[v] < 0) return v;
        int n = 0;
        for (int u = v; ancestor[ancestor[u]] >= 0; u = ancestor[u]) stack[n++] = u;
        work += n;
        while (n > 0) {
            int x = stack[--n];
            int a = ancestor[x];
            if (semi[minLabel[a]] < semi[minLabel[x]]) minLabel[x] = minLabel[a];
            ancestor[x] = ancestor[a];
        }
        return minLabel[v];
    }

    private sealed class GraphBudgetException : Exception {
        public GraphBudgetException(string detail) : base(detail) {}
    }

    public static PerfLeakHprofResult AnalyzeHprof(string path, string[] priorityClasses, int maxGraphObjects) {
        return AnalyzeHprof(path, priorityClasses, maxGraphObjects, false);
    }

    public static PerfLeakHprofResult AnalyzeHprof(string path, string[] priorityClasses, int maxGraphObjects, bool uncompressedOops) {
        return AnalyzeHprof(path, priorityClasses, maxGraphObjects, uncompressedOops, null);
    }

    public static PerfLeakHprofResult AnalyzeHprof(string path, string[] priorityClasses, int maxGraphObjects, bool uncompressedOops, byte[] content) {
        return AnalyzeHprof(path, priorityClasses, maxGraphObjects, uncompressedOops, content, true, DefaultDominatorWork);
    }

    // 支配木 (Dominator Tree) の計算量の上限。計算量は参照の数にほぼ比例するため、通常は時間の上限 (90 秒) に先に達する
    const long DefaultDominatorWork = 1000000000L;

    public static PerfLeakHprofResult AnalyzeHprof(string path, string[] priorityClasses, int maxGraphObjects, bool uncompressedOops, byte[] content, bool allowGraph, long maxDominatorWork) {
        int refHeapBytes = uncompressedOops ? 8 : 4;
        const int instHdrBytes = 12; // HotSpot 64-bit, compressed class pointers

        if (maxGraphObjects <= 0) maxGraphObjects = 2500000;
        PerfLeakHprofResult res = new PerfLeakHprofResult();
        res.Path = path;
        res.Valid = false;
        res.Warning = "";
        res.Mode = "";
        res.ByClass = new Dictionary<string, PerfLeakClassStat>(StringComparer.Ordinal);
        res.StaticRetainers = new List<PerfLeakRetainer>();
        res.TopDominators = new List<PerfLeakRetainer>();
        res.LargeCollections = new List<PerfLeakCollection>();
        res.ClassLoaders = new List<PerfLeakClassLoader>();
        res.DuplicateLoadedClasses = new Dictionary<string, int>(StringComparer.Ordinal);
        res.ClassStaticRetained = new Dictionary<string, long>(StringComparer.Ordinal);

        try {
            res.FileBytes = content == null ? new FileInfo(path).Length : content.LongLength;

            Dictionary<ulong, string> strings = new Dictionary<ulong, string>(65536);
            Dictionary<ulong, ulong> loadClassNameId = new Dictionary<ulong, ulong>(16384);
            Dictionary<ulong, ClassDef> classDefs = new Dictionary<ulong, ClassDef>(16384);
            List<StaticRef> staticRefs = new List<StaticRef>(16384);
            List<RootEntry> roots = new List<RootEntry>(4096);
            Dictionary<ulong, long> instCountByClassId = new Dictionary<ulong, long>(8192);
            Dictionary<ulong, long> objArrCountByClassId = new Dictionary<ulong, long>(2048);
            Dictionary<ulong, long> objArrBytesByClassId = new Dictionary<ulong, long>(2048);
            long[] primArrCount = new long[12];
            long[] primArrBytes = new long[12];

            // Tier 1 node buffers (released immediately if object count exceeds maxGraphObjects)
            bool canGraph = allowGraph;
            bool droppedForObjectLimit = false;
            List<ulong> nodeObjIds = canGraph ? new List<ulong>(65536) : null;
            List<ulong> nodeClassRaw = canGraph ? new List<ulong>(65536) : null; // classObjId, or 0..11 for prim array
            List<byte> nodeKind = canGraph ? new List<byte>(65536) : null; // 1=class, 2=inst, 3=objArr, 4=primArr
            List<long> nodeShallow = canGraph ? new List<long>(65536) : null;

            int idSize = 8;
            bool sawDump = false;
            bool openSegmentedDump = false;

            // ---------------- PASS 1: streaming metadata, histogram, roots, static fields ----------------
            bool gz1;
            res.FullReads++;
            using (FastReader r = new FastReader(OpenHprofStream(path, content, out gz1), 262144)) {
                if (gz1) r.BeginGzipVerification(path, content);
                string ver = r.ReadNullTerminatedAscii(64);
                if (!ver.StartsWith("JAVA PROFILE 1.0.", StringComparison.Ordinal)) {
                    res.Warning = "HPROF ヘッダー形式ではありません: " + ver;
                    return res;
                }
                idSize = (int)r.ReadU4();
                if (idSize != 4 && idSize != 8) {
                    res.Warning = "未対応の HPROF ID サイズです: " + idSize;
                    return res;
                }
                res.IdSize = idSize;
                res.TimestampMs = (long)r.ReadU8();

                byte[] strBuf = new byte[4096];
                try {
                    while (true) {
                        int tag = r.ReadU1OrEof();
                        if (tag < 0) break;
                        r.ReadU4(); // timeMicros
                        long recLen = (long)r.ReadU4();
                        long recordEnd = r.BytesRead + recLen;
                        if (tag == 0x2C) {
                            if (recLen != 0 || !openSegmentedDump) throw new InvalidDataException("不正な HPROF HEAP_DUMP_END");
                            openSegmentedDump = false;
                        } else if (tag == 0x01) { // STRING_IN_UTF8
                            ulong sid = r.ReadId(idSize);
                            int slen = (int)(recLen - idSize);
                            if (slen <= 0) {
                                strings[sid] = "";
                            } else if (slen > 1048576) {
                                r.Skip(slen);
                                strings[sid] = "(long_string)";
                            } else {
                                if (slen > strBuf.Length) strBuf = new byte[slen];
                                r.ReadExact(strBuf, 0, slen);
                                strings[sid] = Encoding.UTF8.GetString(strBuf, 0, slen);
                            }
                        } else if (tag == 0x02) { // LOAD_CLASS
                            r.ReadU4(); // classSerial
                            ulong cid = r.ReadId(idSize);
                            r.ReadU4(); // stackTraceSerial
                            ulong nameId = r.ReadId(idSize);
                            loadClassNameId[cid] = nameId;
                        } else if (tag == 0x0C || tag == 0x1C) { // HEAP_DUMP / HEAP_DUMP_SEGMENT
                            if (tag == 0x0C && openSegmentedDump) throw new InvalidDataException("HPROF セグメントの終端がありません");
                            if (sawDump && !openSegmentedDump)
                                throw new InvalidDataException("HPROF に複数のヒープダンプが含まれています");
                            sawDump = true;
                            if (tag == 0x1C) openSegmentedDump = true;
                            long endPos = recordEnd;
                            while (r.BytesRead < endPos) {
                                byte sub = r.ReadU1();
                                if (sub == 0xFF || sub == 0x05) {
                                    ulong oid = r.ReadId(idSize);
                                    if (oid != 0) roots.Add(new RootEntry { ObjId = oid, Kind = sub });
                                } else if (sub == 0x01) {
                                    ulong oid = r.ReadId(idSize);
                                    r.Skip(idSize);
                                    if (oid != 0) roots.Add(new RootEntry { ObjId = oid, Kind = sub });
                                } else if (sub == 0x02 || sub == 0x03 || sub == 0x08) {
                                    ulong oid = r.ReadId(idSize);
                                    r.Skip(8);
                                    if (oid != 0) roots.Add(new RootEntry { ObjId = oid, Kind = sub });
                                } else if (sub == 0x04 || sub == 0x06) {
                                    ulong oid = r.ReadId(idSize);
                                    r.Skip(4);
                                    if (oid != 0) roots.Add(new RootEntry { ObjId = oid, Kind = sub });
                                } else if (sub == 0x07) {
                                    ulong oid = r.ReadId(idSize);
                                    if (oid != 0) roots.Add(new RootEntry { ObjId = oid, Kind = sub });
                                } else if (sub == 0x20) { // CLASS_DUMP
                                    ulong cid = r.ReadId(idSize);
                                    r.Skip(4); // stackSerial
                                    ulong superId = r.ReadId(idSize);
                                    ulong loaderId = r.ReadId(idSize);
                                    r.Skip((long)idSize * 4L); // signers, protDomain, res1, res2
                                    uint instSize = r.ReadU4();
                                    ushort cpCnt = r.ReadU2();
                                    for (int i = 0; i < cpCnt; i++) {
                                        r.Skip(2);
                                        byte t = r.ReadU1();
                                        r.Skip(HprofTypeSize(t, idSize));
                                    }
                                    ushort stCnt = r.ReadU2();
                                    for (int i = 0; i < stCnt; i++) {
                                        ulong fnId = r.ReadId(idSize);
                                        byte t = r.ReadU1();
                                        if (t == 2) {
                                            ulong tv = r.ReadId(idSize);
                                            if (tv != 0) staticRefs.Add(new StaticRef { ClassId = cid, NameId = fnId, TargetId = tv });
                                        } else {
                                            r.Skip(HprofTypeSize(t, idSize));
                                        }
                                    }
                                    ushort ifCnt = r.ReadU2();
                                    List<FieldDesc> flds = new List<FieldDesc>(ifCnt);
                                    for (int i = 0; i < ifCnt; i++) {
                                        ulong fnId = r.ReadId(idSize);
                                        byte t = r.ReadU1();
                                        flds.Add(new FieldDesc { NameId = fnId, Type = t });
                                    }
                                    ClassDef cd = new ClassDef();
                                    cd.ClassId = cid;
                                    cd.SuperClassId = superId;
                                    cd.ClassLoaderId = loaderId;
                                    cd.RawInstanceSize = instSize;
                                    cd.OwnFields = flds;
                                    if (cid == 0 || classDefs.ContainsKey(cid))
                                        throw new InvalidDataException("CLASS_DUMP のオブジェクト ID が不正または重複しています");
                                    res.TotalClasses++;
                                    classDefs.Add(cid, cd);
                                    if (canGraph) {
                                        nodeObjIds.Add(cid);
                                        nodeClassRaw.Add(cid);
                                        nodeKind.Add(1);
                                        nodeShallow.Add(0L);
                                        if (nodeObjIds.Count > maxGraphObjects) {
                                            canGraph = false;
                                            droppedForObjectLimit = true;
                                            nodeObjIds = null; nodeClassRaw = null; nodeKind = null; nodeShallow = null;
                                        }
                                    }
                                } else if (sub == 0x21) { // INSTANCE_DUMP
                                    ulong oid = r.ReadId(idSize);
                                    r.Skip(4); // stackSerial
                                    ulong cid = r.ReadId(idSize);
                                    uint nbytes = r.ReadU4();
                                    r.Skip(nbytes);
                                    res.TotalInstances++;
                                    res.TotalObjects++;
                                    long cnt;
                                    instCountByClassId[cid] = instCountByClassId.TryGetValue(cid, out cnt) ? cnt + 1 : 1;
                                    if (canGraph) {
                                        nodeObjIds.Add(oid);
                                        nodeClassRaw.Add(cid);
                                        nodeKind.Add(2);
                                        nodeShallow.Add(0L); // populated after class layouts computed
                                        if (nodeObjIds.Count > maxGraphObjects) {
                                            canGraph = false;
                                            droppedForObjectLimit = true;
                                            nodeObjIds = null; nodeClassRaw = null; nodeKind = null; nodeShallow = null;
                                        }
                                    }
                                } else if (sub == 0x22) { // OBJ_ARRAY_DUMP
                                    ulong oid = r.ReadId(idSize);
                                    r.Skip(4); // stackSerial
                                    uint nelem = r.ReadU4();
                                    ulong cid = r.ReadId(idSize);
                                    r.Skip((long)nelem * (long)idSize);
                                    long sh = ((16L + (long)nelem * refHeapBytes + 7L) & ~7L);
                                    res.TotalArrays++;
                                    res.TotalObjects++;
                                    long cnt;
                                    objArrCountByClassId[cid] = objArrCountByClassId.TryGetValue(cid, out cnt) ? cnt + 1 : 1;
                                    long sb2;
                                    objArrBytesByClassId[cid] = objArrBytesByClassId.TryGetValue(cid, out sb2) ? sb2 + sh : sh;
                                    if (canGraph) {
                                        nodeObjIds.Add(oid);
                                        nodeClassRaw.Add(cid);
                                        nodeKind.Add(3);
                                        nodeShallow.Add(sh);
                                        if (nodeObjIds.Count > maxGraphObjects) {
                                            canGraph = false;
                                            droppedForObjectLimit = true;
                                            nodeObjIds = null; nodeClassRaw = null; nodeKind = null; nodeShallow = null;
                                        }
                                    }
                                } else if (sub == 0x23) { // PRIM_ARRAY_DUMP
                                    ulong oid = r.ReadId(idSize);
                                    r.Skip(4); // stackSerial
                                    uint nelem = r.ReadU4();
                                    byte et = r.ReadU1();
                                    int es = HprofTypeSize(et, idSize);
                                    r.Skip((long)nelem * (long)es);
                                    long sh = ((16L + (long)nelem * (long)es + 7L) & ~7L);
                                    res.TotalArrays++;
                                    res.TotalObjects++;
                                    int eti = (et >= 4 && et <= 11) ? et : 8;
                                    primArrCount[eti]++;
                                    primArrBytes[eti] += sh;
                                    if (canGraph) {
                                        nodeObjIds.Add(oid);
                                        nodeClassRaw.Add((ulong)eti);
                                        nodeKind.Add(4);
                                        nodeShallow.Add(sh);
                                        if (nodeObjIds.Count > maxGraphObjects) {
                                            canGraph = false;
                                            droppedForObjectLimit = true;
                                            nodeObjIds = null; nodeClassRaw = null; nodeKind = null; nodeShallow = null;
                                        }
                                    }
                                } else {
                                    throw new InvalidDataException("未対応の HPROF サブレコード: 0x" + sub.ToString("X2"));
                                }
                            }
                        } else {
                            r.Skip(recLen);
                        }
                        if (r.BytesRead != recordEnd)
                            throw new InvalidDataException("HPROF レコード長が一致しません");
                    }
                    if (!sawDump || openSegmentedDump)
                        throw new InvalidDataException("HPROF のヒープレコードまたは終端 0x2C がありません");
                    if (res.TotalObjects == 0 && res.TotalClasses == 0)
                        throw new InvalidDataException("HPROF に解析対象オブジェクトがありません");
                    r.CheckGzipTrailer();
                } catch (EndOfStreamException) {
                    throw new InvalidDataException("HPROF レコードまたはセグメントが途中で切れています");
                }
            }

            // ---------------- Build Class Metadata, Field Layouts & Histogram ----------------
            List<string> fieldNamePool = new List<string>(8192);
            Dictionary<string, int> fieldNameMap = new Dictionary<string, int>(8192, StringComparer.Ordinal);
            Func<string, int> internField = delegate(string fn) {
                int id;
                if (!fieldNameMap.TryGetValue(fn, out id)) {
                    id = fieldNamePool.Count;
                    fieldNamePool.Add(fn);
                    fieldNameMap[fn] = id;
                }
                return id;
            };
            int fldArrayElem = internField("[]");
            int fldLoadedClass = internField("<loaded class>");

            List<string> classNamesByIdx = new List<string>(classDefs.Count + 16);
            List<string> classOriginByIdx = new List<string>(classDefs.Count + 16);
            Dictionary<string, int> classNameToIdx = new Dictionary<string, int>(StringComparer.Ordinal);
            Func<string, int> getClassIdx = delegate(string decName) {
                int idx;
                if (!classNameToIdx.TryGetValue(decName, out idx)) {
                    idx = classNamesByIdx.Count;
                    classNamesByIdx.Add(decName);
                    classOriginByIdx.Add(ClassifyOrigin(decName, ""));
                    classNameToIdx[decName] = idx;
                }
                return idx;
            };

            Dictionary<string, int> classNameDefCounts = new Dictionary<string, int>(StringComparer.Ordinal);
            foreach (KeyValuePair<ulong, ClassDef> kv in classDefs) {
                ClassDef cd = kv.Value;
                ulong nameId;
                string rawName = "(unknown)";
                if (loadClassNameId.TryGetValue(cd.ClassId, out nameId)) {
                    string s;
                    if (strings.TryGetValue(nameId, out s)) rawName = s;
                }
                cd.DecodedName = DecodeClassName(rawName);
                cd.Origin = ClassifyOrigin(cd.DecodedName, "");
                cd.ProgramName = ExtractProgramName(cd.DecodedName);
                cd.PackageName = ExtractPackageName(cd.DecodedName);
                cd.ClassIdx = getClassIdx(cd.DecodedName);
                int dc;
                classNameDefCounts[cd.DecodedName] = classNameDefCounts.TryGetValue(cd.DecodedName, out dc) ? dc + 1 : 1;
            }
            // Also register any LOAD_CLASS without CLASS_DUMP (e.g. array classes)
            Dictionary<ulong, int> arrayClassIdToIdx = new Dictionary<ulong, int>(2048);
            foreach (KeyValuePair<ulong, ulong> kv in loadClassNameId) {
                string rawName;
                if (!strings.TryGetValue(kv.Value, out rawName)) rawName = "(unknown)";
                string dec = DecodeClassName(rawName);
                arrayClassIdToIdx[kv.Key] = getClassIdx(dec);
            }
            int[] primClassIdx = new int[12];
            for (int et = 4; et <= 11; et++) primClassIdx[et] = getClassIdx(PrimArrayName((byte)et));

            // Fixed estimation model for both snapshots; HPROF IDs are serialized
            // handles, and neither their width nor the payload size reveals VM layout flags.

            // Compute inherited field layouts, weak-ref markers, collection size offsets, and heap shallow sizes
            foreach (KeyValuePair<ulong, ClassDef> kv in classDefs) {
                ClassDef cd = kv.Value;
                List<int> refOffs = new List<int>();
                List<int> refFids = new List<int>();
                List<bool> refWeaks = new List<bool>();
                int curOff = 0;
                int heapFieldBytes = 0;
                bool isRefSubclass = false;
                bool isLoaderSub = false;
                string colFieldName;
                bool colLong;
                string colArrayName;
                string colCellsName;
                cd.IsCollection = IsCollectionClassName(cd.DecodedName, out colFieldName, out colLong, out colArrayName, out colCellsName);
                cd.ColSizeOffset = -1;
                cd.ColSizeIsLong = colLong;
                cd.ColArrayOffset = -1;
                cd.ColCellsOffset = -1;
                cd.IsCounterCell = (cd.DecodedName == "java.util.concurrent.ConcurrentHashMap$CounterCell");
                cd.CounterCellValueOffset = -1;

                // First detect ancestor properties
                ulong anc = cd.ClassId;
                int guard = 0;
                while (anc != 0 && guard < 64) {
                    guard++;
                    ClassDef acd;
                    if (!classDefs.TryGetValue(anc, out acd)) break;
                    if (acd.DecodedName == "java.lang.ref.Reference") isRefSubclass = true;
                    if (acd.DecodedName == "java.lang.ClassLoader") isLoaderSub = true;
                    anc = acd.SuperClassId;
                }
                cd.IsClassLoaderClass = isLoaderSub;

                anc = cd.ClassId;
                guard = 0;
                while (anc != 0 && guard < 64) {
                    guard++;
                    ClassDef acd;
                    if (!classDefs.TryGetValue(anc, out acd)) break;
                    bool onRefClass = (acd.DecodedName == "java.lang.ref.Reference");
                    for (int i = 0; i < acd.OwnFields.Count; i++) {
                        FieldDesc fd = acd.OwnFields[i];
                        string fn;
                        if (!strings.TryGetValue(fd.NameId, out fn)) fn = "field" + i;
                        int fsize = HprofTypeSize(fd.Type, idSize);
                        heapFieldBytes += HeapFieldSize(fd.Type, idSize, refHeapBytes);
                        if (fd.Type == 2) {
                            bool weak = isRefSubclass && onRefClass && (fn == "referent" || fn == "discovered");
                            refOffs.Add(curOff);
                            refFids.Add(internField(fn));
                            refWeaks.Add(weak);
                            if (cd.IsCollection && cd.ColArrayOffset < 0 && colArrayName != null && fn == colArrayName) {
                                cd.ColArrayOffset = curOff;
                            } else if (cd.IsCollection && cd.ColCellsOffset < 0 && colCellsName != null && fn == colCellsName) {
                                cd.ColCellsOffset = curOff;
                            }
                        } else if (cd.IsCollection && cd.ColSizeOffset < 0 && colFieldName != null && fn == colFieldName) {
                            if ((!colLong && fd.Type == 10) || (colLong && fd.Type == 11)) {
                                cd.ColSizeOffset = curOff;
                            }
                        } else if (cd.IsCounterCell && cd.CounterCellValueOffset < 0 && fn == "value" && fd.Type == 11) {
                            cd.CounterCellValueOffset = curOff;
                        }
                        curOff += fsize;
                    }
                    anc = acd.SuperClassId;
                }
                cd.RefOffsets = refOffs.ToArray();
                cd.RefFieldNameIds = refFids.ToArray();
                cd.RefIsWeak = refWeaks.ToArray();
                int hdr = instHdrBytes;
                int aligned = ((hdr + heapFieldBytes + 7) & ~7);
                cd.HeapShallowSize = aligned < 16 ? 16 : aligned;
            }

            // Populate Pass 1 class shallow stats
            Func<string, PerfLeakClassStat> getStat = delegate(string decName) {
                PerfLeakClassStat st;
                if (!res.ByClass.TryGetValue(decName, out st)) {
                    st = new PerfLeakClassStat();
                    st.ClassName = decName;
                    st.Origin = ClassifyOrigin(decName, "");
                    st.ProgramName = ExtractProgramName(decName);
                    st.PackageName = ExtractPackageName(decName);
                    int dc;
                    st.DuplicateLoaders = classNameDefCounts.TryGetValue(decName, out dc) ? dc : 1;
                    res.ByClass[decName] = st;
                }
                return st;
            };
            foreach (KeyValuePair<ulong, long> kv in instCountByClassId) {
                ClassDef cd;
                string nm = "(unknown)";
                int sh = 16;
                if (classDefs.TryGetValue(kv.Key, out cd)) { nm = cd.DecodedName; sh = cd.HeapShallowSize; }
                PerfLeakClassStat st = getStat(nm);
                st.Instances += kv.Value;
                long b = kv.Value * (long)sh;
                st.ShallowBytes += b;
                res.TotalShallowBytes += b;
            }
            foreach (KeyValuePair<ulong, long> kv in objArrCountByClassId) {
                int cidx;
                string nm = arrayClassIdToIdx.TryGetValue(kv.Key, out cidx) ? classNamesByIdx[cidx] : "java.lang.Object[]";
                PerfLeakClassStat st = getStat(nm);
                st.Instances += kv.Value;
                long b = objArrBytesByClassId[kv.Key];
                st.ShallowBytes += b;
                res.TotalShallowBytes += b;
            }
            for (int et = 4; et <= 11; et++) {
                if (primArrCount[et] <= 0) continue;
                PerfLeakClassStat st = getStat(PrimArrayName((byte)et));
                st.Instances += primArrCount[et];
                long pb = primArrBytes[et];
                st.ShallowBytes += pb;
                res.TotalShallowBytes += pb;
            }
            foreach (KeyValuePair<string, int> kv in classNameDefCounts) {
                if (kv.Value > 1 && !kv.Key.Contains("$$Lambda")) {
                    res.DuplicateLoadedClasses[kv.Key] = kv.Value;
                }
            }

            // ClassLoader statistics from CLASS_DUMP
            Dictionary<ulong, int> loaderClassCounts = new Dictionary<ulong, int>();
            Dictionary<ulong, List<string>> loaderAppSamples = new Dictionary<ulong, List<string>>();
            foreach (KeyValuePair<ulong, ClassDef> kv in classDefs) {
                ClassDef cd = kv.Value;
                int lc;
                loaderClassCounts[cd.ClassLoaderId] = loaderClassCounts.TryGetValue(cd.ClassLoaderId, out lc) ? lc + 1 : 1;
                if (cd.Origin == "アプリ / 業務候補") {
                    List<string> ls;
                    if (!loaderAppSamples.TryGetValue(cd.ClassLoaderId, out ls)) {
                        ls = new List<string>(5);
                        loaderAppSamples[cd.ClassLoaderId] = ls;
                    }
                    if (ls.Count < 5) ls.Add(cd.DecodedName);
                }
            }

            // ---------------- PASS 2: Tier 1 (Exact Graph + Dominator Tree) OR Tier 2 (Streaming) ----------------
            bool ranDetailedGraph = false;
            // 2 回目の読み込みで確定した値。読み終えたあとに詳細グラフを打ち切った場合は、ファイルを読み直さずにこの値から大規模ヒープ向けの結果を作る
            bool pass2Completed = false;
            ULongIntMap idToNode = null;
            int[] nodeClassIdx = null;
            byte[] nodeK = null;
            int[] nodeColSize = null;
            List<int> colNodes = null;
            if (canGraph && nodeObjIds != null && nodeObjIds.Count > 0) {
                try {
                res.IsDetailedGraph = true;
                res.Mode = "詳細グラフ解析（Dominator Tree・推定保持サイズ・GC ルート経路）";
                int nNodes = nodeObjIds.Count; // 1..nNodes (0 = SuperRoot)
                idToNode = new ULongIntMap(nNodes + 64);
                nodeClassIdx = new int[nNodes + 1];
                long[] nodeSh = new long[nNodes + 1];
                nodeK = new byte[nNodes + 1];
                nodeColSize = new int[nNodes + 1];
                for (int i = 0; i < nNodes; i++) {
                    int ni = i + 1;
                    if (nodeObjIds[i] == 0 || !idToNode.TryAdd(nodeObjIds[i], ni))
                        throw new InvalidDataException("HPROF のオブジェクト ID が不正または重複しています");
                    byte nk = nodeKind[i];
                    nodeK[ni] = nk;
                    if (nk == 1) {
                        ClassDef cd;
                        nodeClassIdx[ni] = classDefs.TryGetValue(nodeClassRaw[i], out cd) ? cd.ClassIdx : getClassIdx(UnknownClassName);
                        nodeSh[ni] = 0L;
                    } else if (nk == 2) {
                        ClassDef cd;
                        if (classDefs.TryGetValue(nodeClassRaw[i], out cd)) {
                            nodeClassIdx[ni] = cd.ClassIdx;
                            nodeSh[ni] = cd.HeapShallowSize;
                        } else {
                            nodeClassIdx[ni] = getClassIdx(UnknownClassName);
                            nodeSh[ni] = 16L;
                        }
                    } else if (nk == 3) {
                        int cidx;
                        nodeClassIdx[ni] = arrayClassIdToIdx.TryGetValue(nodeClassRaw[i], out cidx) ? cidx : getClassIdx("java.lang.Object[]");
                        nodeSh[ni] = nodeShallow[i];
                    } else {
                        int eti = (int)nodeClassRaw[i];
                        nodeClassIdx[ni] = primClassIdx[(eti >= 4 && eti <= 11) ? eti : 8];
                        nodeSh[ni] = nodeShallow[i];
                    }
                }
                // Release temporary Pass 1 node lists immediately to free RAM
                nodeObjIds = null; nodeClassRaw = null; nodeKind = null; nodeShallow = null;

                // Forward-star outgoing edges
                int[] head = new int[nNodes + 1];
                for (int i = 0; i <= nNodes; i++) head[i] = -1;
                const int maxGraphEdges = 8000000;
                var graphClock = System.Diagnostics.Stopwatch.StartNew();
                Action checkGraphTime = delegate {
                    if (graphClock.ElapsedMilliseconds >= 90000)
                        throw new GraphBudgetException("詳細グラフの解析時間が上限 (90 秒) に達した");
                };
                int edgeCap = Math.Min(maxGraphEdges, Math.Max(65536, nNodes));
                int[] edgeTo = new int[edgeCap];
                int[] edgeNext = new int[edgeCap];
                int[] edgeField = new int[edgeCap];
                int edgeCount = 0;
                Action<int, int, int> addEdge = delegate(int u, int v, int fid) {
                    if (u < 0 || v <= 0 || u == v) return;
                    if (edgeCount >= maxGraphEdges) throw new GraphBudgetException("オブジェクト間の参照の数が詳細グラフ解析の上限 (" + maxGraphEdges.ToString("N0", CultureInfo.InvariantCulture) + ") に達した");
                    if ((edgeCount & 65535) == 0) checkGraphTime();
                    if (edgeCount >= edgeCap) {
                        int newCap = Math.Min(maxGraphEdges, edgeCap * 2);
                        Array.Resize(ref edgeTo, newCap);
                        Array.Resize(ref edgeNext, newCap);
                        Array.Resize(ref edgeField, newCap);
                        edgeCap = newCap;
                    }
                    edgeTo[edgeCount] = v;
                    edgeNext[edgeCount] = head[u];
                    edgeField[edgeCount] = fid;
                    head[u] = edgeCount;
                    edgeCount++;
                };

                // Track static field node edges and large collections
                colNodes = new List<int>(1024);

                // Add GC Root edges (sorted so higher-priority roots come first in BFS; note forward-star reverses push order, so push lowest priority first!)
                roots.Sort(delegate(RootEntry a, RootEntry b) { return RootPriority(b.Kind).CompareTo(RootPriority(a.Kind)); });
                // An object can be a root of several kinds (e.g. a Thread is both a thread object and a local of its own frame): label it with the highest priority one.
                Dictionary<int, byte> bestRootKind = new Dictionary<int, byte>();
                for (int i = 0; i < roots.Count; i++) {
                    int ni = idToNode.GetOrDefault(roots[i].ObjId, 0);
                    if (ni > 0) bestRootKind[ni] = roots[i].Kind;       // (優先度の低い順に並んでいるため、最後に書いた種類が最も優先度が高い)
                }
                HashSet<int> rootedNodes = new HashSet<int>();
                for (int i = 0; i < roots.Count; i++) {
                    int ni = idToNode.GetOrDefault(roots[i].ObjId, 0);
                    if (ni > 0 && bestRootKind[ni] == roots[i].Kind && rootedNodes.Add(ni)) {
                        addEdge(0, ni, internField(RootKindLabel(roots[i].Kind)));
                    }
                }
                // ClassLoader -> loaded Class edges (and bootstrap classes rooted from SuperRoot)
                foreach (KeyValuePair<ulong, ClassDef> kv in classDefs) {
                    ClassDef cd = kv.Value;
                    int cNode = idToNode.GetOrDefault(cd.ClassId, 0);
                    if (cNode <= 0) continue;
                    if (cd.ClassLoaderId != 0) {
                        int lNode = idToNode.GetOrDefault(cd.ClassLoaderId, 0);
                        if (lNode > 0) {
                            addEdge(lNode, cNode, fldLoadedClass);
                            addEdge(cNode, lNode, internField("<defining ClassLoader>"));
                        }
                    } else {
                        if (rootedNodes.Add(cNode)) addEdge(0, cNode, internField("[BootstrapClass]"));
                    }
                }
                // Class -> static field target edges
                for (int i = 0; i < staticRefs.Count; i++) {
                    StaticRef sr = staticRefs[i];
                    int cNode = idToNode.GetOrDefault(sr.ClassId, 0);
                    int tNode = idToNode.GetOrDefault(sr.TargetId, 0);
                    if (cNode > 0 && tNode > 0) {
                        string fn;
                        if (!strings.TryGetValue(sr.NameId, out fn)) fn = "field";
                        addEdge(cNode, tNode, internField("static " + fn));
                    }
                }

                // Stream Pass 2: INSTANCE_DUMP and OBJ_ARRAY_DUMP strong edges + collection sizes
                bool gz2;
                byte[] instBuf = new byte[4096];
                List<KeyValuePair<int, ulong>> cowRefs = null;
                List<ChmPending> chmPending = null;
                Dictionary<ulong, int> objArrLen = null;
                Dictionary<ulong, long> counterCellVal = null;
                Dictionary<ulong, ulong[]> counterCellArrays = null;
                res.FullReads++;
                using (FastReader r = new FastReader(OpenHprofStream(path, content, out gz2), 262144)) {
                    r.ReadNullTerminatedAscii(64);
                    r.ReadU4(); // idSize
                    r.ReadU8(); // ts
                    try {
                        while (true) {
                            int tag = r.ReadU1OrEof();
                            if (tag < 0) break;
                            r.ReadU4();
                            long recLen = (long)r.ReadU4();
                            if (tag != 0x0C && tag != 0x1C) {
                                r.Skip(recLen);
                                continue;
                            }
                            long endPos = r.BytesRead + recLen;
                            while (r.BytesRead < endPos) {
                                byte sub = r.ReadU1();
                                if (sub == 0xFF || sub == 0x05 || sub == 0x07) { r.Skip(idSize); }
                                else if (sub == 0x01) { r.Skip((long)idSize * 2L); }
                                else if (sub == 0x02 || sub == 0x03 || sub == 0x08) { r.Skip((long)idSize + 8L); }
                                else if (sub == 0x04 || sub == 0x06) { r.Skip((long)idSize + 4L); }
                                else if (sub == 0x20) {
                                    r.Skip((long)idSize * 7L + 8L);
                                    ushort cpCnt = r.ReadU2();
                                    for (int i = 0; i < cpCnt; i++) { r.Skip(2); byte t = r.ReadU1(); r.Skip(HprofTypeSize(t, idSize)); }
                                    ushort stCnt = r.ReadU2();
                                    for (int i = 0; i < stCnt; i++) { r.Skip(idSize); byte t = r.ReadU1(); r.Skip(HprofTypeSize(t, idSize)); }
                                    ushort ifCnt = r.ReadU2();
                                    r.Skip((long)ifCnt * ((long)idSize + 1L));
                                } else if (sub == 0x21) { // INSTANCE_DUMP
                                    ulong oid = r.ReadId(idSize);
                                    r.Skip(4);
                                    ulong cid = r.ReadId(idSize);
                                    int nbytes = (int)r.ReadU4();
                                    ClassDef cd;
                                    int srcNode = idToNode.GetOrDefault(oid, 0);
                                    if (nbytes > 0 && classDefs.TryGetValue(cid, out cd) && ((srcNode > 0 && (cd.RefOffsets.Length > 0 || cd.IsCollection)) || (cd.IsCounterCell && cd.CounterCellValueOffset >= 0))) {
                                        if (nbytes > instBuf.Length) instBuf = new byte[nbytes];
                                        r.ReadExact(instBuf, 0, nbytes);
                                        if (cd.IsCounterCell && cd.CounterCellValueOffset >= 0 && cd.CounterCellValueOffset + 8 <= nbytes) {
                                            if (counterCellVal == null) counterCellVal = new Dictionary<ulong, long>();
                                            counterCellVal[oid] = ReadBigEndianI8(instBuf, cd.CounterCellValueOffset);
                                        }
                                        if (srcNode > 0) {
                                            for (int i = 0; i < cd.RefOffsets.Length; i++) {
                                                if (cd.RefIsWeak[i]) continue;
                                                int off = cd.RefOffsets[i];
                                                if (off + idSize > nbytes) break;
                                                ulong tid = ReadBigEndianId(instBuf, off, idSize);
                                                if (tid != 0) {
                                                    int dstNode = idToNode.GetOrDefault(tid, 0);
                                                    if (dstNode > 0) addEdge(srcNode, dstNode, cd.RefFieldNameIds[i]);
                                                }
                                            }
                                            if (cd.IsCollection) {
                                                if (cd.ColArrayOffset >= 0 && cd.ColArrayOffset + idSize <= nbytes) {
                                                    ulong arrId = ReadBigEndianId(instBuf, cd.ColArrayOffset, idSize);
                                                    if (arrId != 0) {
                                                        if (cowRefs == null) cowRefs = new List<KeyValuePair<int, ulong>>();
                                                        cowRefs.Add(new KeyValuePair<int, ulong>(srcNode, arrId));
                                                    }
                                                } else if (cd.ColSizeOffset >= 0) {
                                                    long lv = 0;
                                                    bool hasVal = false;
                                                    if (cd.ColSizeIsLong && cd.ColSizeOffset + 8 <= nbytes) {
                                                        lv = ReadBigEndianI8(instBuf, cd.ColSizeOffset);
                                                        hasVal = true;
                                                    } else if (!cd.ColSizeIsLong && cd.ColSizeOffset + 4 <= nbytes) {
                                                        lv = ReadBigEndianI4(instBuf, cd.ColSizeOffset);
                                                        hasVal = true;
                                                    }
                                                    if (hasVal) {
                                                        ulong cellsId = (cd.ColCellsOffset >= 0 && cd.ColCellsOffset + idSize <= nbytes) ? ReadBigEndianId(instBuf, cd.ColCellsOffset, idSize) : 0UL;
                                                        if (cellsId != 0) {
                                                            if (chmPending == null) chmPending = new List<ChmPending>();
                                                            chmPending.Add(new ChmPending { Node = srcNode, ObjId = oid, BaseCount = lv, CellsArrayId = cellsId });
                                                        } else {
                                                            int csz = lv > int.MaxValue ? int.MaxValue : (lv < 0 ? 0 : (int)lv);
                                                            nodeColSize[srcNode] = csz;
                                                            if (csz >= 20) colNodes.Add(srcNode);
                                                        }
                                                    }
                                                }
                                            }
                                        }
                                    } else {
                                        r.Skip(nbytes);
                                    }
                                } else if (sub == 0x22) { // OBJ_ARRAY_DUMP
                                    ulong oid = r.ReadId(idSize);
                                    r.Skip(4);
                                    uint nelem = r.ReadU4();
                                    ulong arrayClassId = r.ReadId(idSize);
                                    if (nelem >= 20) {
                                        if (objArrLen == null) objArrLen = new Dictionary<ulong, int>();
                                        objArrLen[oid] = nelem > (uint)int.MaxValue ? int.MaxValue : (int)nelem;
                                    }
                                    int aci;
                                    bool isCounterCellArr = nelem > 0 && arrayClassIdToIdx.TryGetValue(arrayClassId, out aci) && classNamesByIdx[aci] == "java.util.concurrent.ConcurrentHashMap$CounterCell[]";
                                    int srcNode = idToNode.GetOrDefault(oid, 0);
                                    if ((srcNode > 0 && nelem > 0) || isCounterCellArr) {
                                        ulong[] cellElems = isCounterCellArr ? new ulong[nelem] : null;
                                        for (uint i = 0; i < nelem; i++) {
                                            ulong tid = r.ReadId(idSize);
                                            if (cellElems != null) cellElems[i] = tid;
                                            if (srcNode > 0 && tid != 0) {
                                                int dstNode = idToNode.GetOrDefault(tid, 0);
                                                if (dstNode > 0) addEdge(srcNode, dstNode, fldArrayElem);
                                            }
                                        }
                                        if (cellElems != null) {
                                            if (counterCellArrays == null) counterCellArrays = new Dictionary<ulong, ulong[]>();
                                            counterCellArrays[oid] = cellElems;
                                        }
                                    } else {
                                        r.Skip((long)nelem * (long)idSize);
                                    }
                                } else if (sub == 0x23) {
                                    r.Skip((long)idSize + 4L);
                                    uint nelem = r.ReadU4();
                                    byte et = r.ReadU1();
                                    r.Skip((long)nelem * (long)HprofTypeSize(et, idSize));
                                } else {
                                    long remSeg = endPos - r.BytesRead;
                                    if (remSeg > 0) r.Skip(remSeg);
                                    break;
                                }
                            }
                        }
                        r.CheckGzipTrailer();
                    } catch (EndOfStreamException) {
                        throw new InvalidDataException("HPROF の 2 回目の読み込み中にデータが途中で切れました");
                    }
                }
                if (cowRefs != null && objArrLen != null) {
                    for (int i = 0; i < cowRefs.Count; i++) {
                        int len;
                        if (objArrLen.TryGetValue(cowRefs[i].Value, out len) && len >= 20) {
                            nodeColSize[cowRefs[i].Key] = len;
                            colNodes.Add(cowRefs[i].Key);
                        }
                    }
                }
                if (chmPending != null) {
                    for (int i = 0; i < chmPending.Count; i++) {
                        ChmPending cp = chmPending[i];
                        long sum = cp.BaseCount;
                        ulong[] elems;
                        if (counterCellArrays != null && counterCellVal != null && counterCellArrays.TryGetValue(cp.CellsArrayId, out elems)) {
                            for (int j = 0; j < elems.Length; j++) {
                                long cv;
                                if (elems[j] != 0 && counterCellVal.TryGetValue(elems[j], out cv)) sum += cv;
                            }
                        }
                        int csz = sum > int.MaxValue ? int.MaxValue : (sum < 0 ? 0 : (int)sum);
                        nodeColSize[cp.Node] = csz;
                        if (csz >= 20) colNodes.Add(cp.Node);
                    }
                }
                cowRefs = null; chmPending = null; objArrLen = null; counterCellVal = null; counterCellArrays = null;
                pass2Completed = true;

                // Connect any static-holding Class nodes not yet reachable from roots via ClassLoader
                // First run BFS from SuperRoot to compute shortest paths AND reachability
                int[] bfsParent = new int[nNodes + 1];
                int[] bfsField = new int[nNodes + 1];
                for (int i = 0; i <= nNodes; i++) { bfsParent[i] = -1; bfsField[i] = -1; }
                int[] bfsQueue = new int[nNodes + 1];
                int qh = 0, qt = 0;
                bfsParent[0] = 0;
                bfsQueue[qt++] = 0;
                while (qh < qt) {
                    int u = bfsQueue[qh++];
                    for (int e = head[u]; e != -1; e = edgeNext[e]) {
                        int v = edgeTo[e];
                        if (bfsParent[v] == -1) {
                            bfsParent[v] = u;
                            bfsField[v] = edgeField[e];
                            bfsQueue[qt++] = v;
                        }
                    }
                }
                bfsQueue = null;

                // Iterative DFS from SuperRoot (0): preorder numbers for the dominator tree, Reverse Post-Order for the output order
                int[] preNum = new int[nNodes + 1];      // node -> preorder number (-1 = not reachable)
                int[] vertex = new int[nNodes + 1];      // preorder number -> node
                int[] dfsParent = new int[nNodes + 1];   // preorder number -> preorder number of the DFS parent
                for (int i = 0; i <= nNodes; i++) preNum[i] = -1;
                int[] stkNode = new int[nNodes + 1];
                int[] stkEdge = new int[nNodes + 1];
                int[] postOrder = new int[nNodes + 1];
                int preCount = 1;
                int poCount = 0;
                int top = 0;
                preNum[0] = 0;
                stkNode[0] = 0;
                stkEdge[0] = head[0];
                while (top >= 0) {
                    int u = stkNode[top];
                    int e = stkEdge[top];
                    if (e != -1) {
                        stkEdge[top] = edgeNext[e];
                        int v = edgeTo[e];
                        if (preNum[v] < 0) {
                            dfsParent[preCount] = preNum[u];
                            vertex[preCount] = v;
                            preNum[v] = preCount++;
                            top++;
                            stkNode[top] = v;
                            stkEdge[top] = head[v];
                        }
                    } else {
                        postOrder[poCount++] = u;
                        top--;
                    }
                }

                int rpoCount = poCount;
                int[] rpoNodes = new int[rpoCount];
                for (int i = 0; i < rpoCount; i++) rpoNodes[i] = postOrder[rpoCount - 1 - i];
                postOrder = null;

                // Build predecessor lists for reachable nodes
                int[] predHead = new int[nNodes + 1];
                for (int i = 0; i <= nNodes; i++) predHead[i] = -1;
                int predCap = Math.Max(1024, edgeCount);
                int[] predFrom = new int[predCap];
                int[] predNext = new int[predCap];
                int predCnt = 0;
                for (int i = 0; i < rpoCount; i++) {
                    int u = rpoNodes[i];
                    for (int e = head[u]; e != -1; e = edgeNext[e]) {
                        int v = edgeTo[e];
                        if (v > 0 && preNum[v] >= 0 && u != v) {
                            if (predCnt >= predCap) {
                                int nc = predCap * 2;
                                Array.Resize(ref predFrom, nc);
                                Array.Resize(ref predNext, nc);
                                predCap = nc;
                            }
                            predFrom[predCnt] = u;
                            predNext[predCnt] = predHead[v];
                            predHead[v] = predCnt;
                            predCnt++;
                        }
                    }
                }

                // Dominator tree by Lengauer-Tarjan (path compression). Every array is indexed by preorder number.
                // The cost follows the number of references and not the shape of the graph: iterating to a fixed point needs
                // about one round per element for a doubly linked list (java.util.LinkedList), so such heaps never finished.
                int[] semi = new int[rpoCount];
                int[] minLabel = new int[rpoCount];
                int[] ancestor = new int[rpoCount];
                int[] domPre = new int[rpoCount];
                int[] bucketNext = new int[rpoCount];
                int[] bucketHead = stkEdge;              // (DFS のスタックの配列を使い回す)
                int[] pathStack = stkNode;
                for (int i = 0; i < rpoCount; i++) { semi[i] = i; minLabel[i] = i; ancestor[i] = -1; bucketHead[i] = -1; }
                long domWork = 0;
                long domSteps = 0;
                for (int w = rpoCount - 1; w >= 1; w--) {
                    int sw = w;
                    for (int pe = predHead[vertex[w]]; pe != -1; pe = predNext[pe]) {
                        if ((++domSteps & 65535) == 0) checkGraphTime();
                        if (++domWork > maxDominatorWork) throw new GraphBudgetException("支配木 (Dominator Tree) の計算量が上限に達した");
                        int s = semi[MinSemiVertex(preNum[predFrom[pe]], ancestor, minLabel, semi, pathStack, ref domWork)];
                        if (s < sw) sw = s;
                    }
                    semi[w] = sw;
                    bucketNext[w] = bucketHead[sw];
                    bucketHead[sw] = w;
                    int parent = dfsParent[w];
                    ancestor[w] = parent;
                    for (int v = bucketHead[parent]; v != -1; v = bucketNext[v]) {
                        int u = MinSemiVertex(v, ancestor, minLabel, semi, pathStack, ref domWork);
                        domPre[v] = semi[u] < semi[v] ? u : parent;
                    }
                    bucketHead[parent] = -1;
                }
                int[] idom = new int[nNodes + 1];
                for (int i = 0; i <= nNodes; i++) idom[i] = -1;
                idom[0] = 0;
                for (int w = 1; w < rpoCount; w++) {
                    if (domPre[w] != semi[w]) domPre[w] = domPre[domPre[w]];
                    idom[vertex[w]] = vertex[domPre[w]];
                }
                semi = null; minLabel = null; ancestor = null; domPre = null; bucketNext = null; bucketHead = null; pathStack = null;
                stkNode = null; stkEdge = null; preNum = null; vertex = null; dfsParent = null;

                // Bottom-up Retained Size aggregation
                long[] retained = new long[nNodes + 1];
                for (int i = 0; i < rpoCount; i++) {
                    int nd = rpoNodes[i];
                    retained[nd] = nodeSh[nd];
                    if (nd > 0 && nodeK[nd] != 1) {
                        res.ReachableObjects++;
                        res.ReachableBytes += nodeSh[nd];
                    }
                }
                for (int i = rpoCount - 1; i >= 1; i--) {
                    int nd = rpoNodes[i];
                    int d = idom[nd];
                    if (d >= 0) retained[d] += retained[nd];
                }

                // Traverse the dominator tree with an active count per class. Only
                // outermost instances of a class contribute; depth never affects the result.
                long[] classRetained = new long[classNamesByIdx.Count];
                int[] activeClass = new int[classNamesByIdx.Count];
                int[] domFirst = new int[nNodes + 1];
                int[] domSibling = new int[nNodes + 1];
                for (int i = 1; i < rpoCount; i++) {
                    int node = rpoNodes[i], parent = idom[node];
                    if (parent < 0) throw new GraphBudgetException("支配木 (Dominator Tree) を完成できなかった");
                    domSibling[node] = domFirst[parent];
                    domFirst[parent] = node;
                }
                bool needDomInterval = colNodes.Count > 0 || staticRefs.Count > 0;
                int[] domEnter = needDomInterval ? new int[nNodes + 1] : null;
                int[] domEnd = needDomInterval ? new int[nNodes + 1] : null;
                int order = 0;
                long walks = 0;
                int cursor = 0;
                while (true) {
                    if ((++walks & 65535) == 0) checkGraphTime();
                    int child = domFirst[cursor];
                    if (child > 0) {
                        domFirst[cursor] = domSibling[child];
                        cursor = child;
                        if (domEnter != null) domEnter[cursor] = ++order;
                        int ci = nodeClassIdx[cursor];
                        if (nodeK[cursor] != 1 && activeClass[ci]++ == 0)
                            classRetained[ci] += retained[cursor];
                    } else {
                        if (cursor == 0) break;
                        if (domEnd != null) domEnd[cursor] = order;
                        if (nodeK[cursor] != 1) activeClass[nodeClassIdx[cursor]]--;
                        cursor = idom[cursor];
                    }
                }
                domFirst = null; domSibling = null;

                // A field retained size equals the target's retained size when this static
                // field is the sole external incoming edge into target's dominated subtree
                // (ignoring internal back-edges such as HashMap$EntrySet.this$0 -> HashMap).
                HashSet<int> exclusiveStaticTargets = new HashSet<int>();
                for (int si = 0; si < staticRefs.Count; si++) {
                    if ((si & 65535) == 0) checkGraphTime();
                    StaticRef sr = staticRefs[si];
                    int target = idToNode.GetOrDefault(sr.TargetId, 0);
                    int owner = idToNode.GetOrDefault(sr.ClassId, 0);
                    if (target <= 0 || owner <= 0 || idom[target] != owner) continue;
                    int tEnter = domEnter != null ? domEnter[target] : 0;
                    int tEnd = domEnd != null ? domEnd[target] : 0;
                    if (tEnter <= 0) continue;
                    int extCount = 0;
                    int extFrom = -1;
                    for (int edge = predHead[target]; edge >= 0; edge = predNext[edge]) {
                        int u = predFrom[edge];
                        int uEnter = domEnter[u];
                        if (uEnter >= tEnter && uEnter <= tEnd) continue;
                        extCount++;
                        extFrom = u;
                        if (extCount > 1) break;
                    }
                    if (extCount == 1 && extFrom == owner) exclusiveStaticTargets.Add(target);
                }
                predHead = null; predFrom = null; predNext = null;

                for (int ci = 0; ci < classNamesByIdx.Count; ci++) {
                    if (classRetained[ci] <= 0) continue;
                    PerfLeakClassStat st;
                    if (res.ByClass.TryGetValue(classNamesByIdx[ci], out st)) {
                        st.RetainedBytes = classRetained[ci];
                    }
                }

                // Helper: format shortest path from GC Root to node
                Func<int, string> formatPath = delegate(int targetNode) {
                    if (targetNode <= 0 || bfsParent[targetNode] == -1) return "(GC ルートから到達不可)";
                    List<int> chain = new List<int>(16);
                    int cur = targetNode;
                    int lim = 0;
                    while (cur > 0 && lim < 32) {
                        chain.Add(cur);
                        int p = bfsParent[cur];
                        if (p == cur) break;
                        cur = p;
                        lim++;
                    }
                    chain.Reverse();
                    // If the path passes through a Class object followed by a static field, start directly from that static holder for clarity
                    int startIdx = 0;
                    for (int i = 0; i + 1 < chain.Count; i++) {
                        int nd = chain[i];
                        int nxt = chain[i + 1];
                        int nfid = bfsField[nxt];
                        string nfl = (nfid >= 0 && nfid < fieldNamePool.Count) ? fieldNamePool[nfid] : "";
                        if (nodeK[nd] == 1 && nfl.StartsWith("static ", StringComparison.Ordinal)) {
                            startIdx = i;
                        }
                    }
                    StringBuilder sb = new StringBuilder(160);
                    int n = chain.Count - startIdx;
                    for (int k = 0; k < n; k++) {
                        if (n > 8 && k == 4) {
                            sb.Append(" -> ... (+").Append(n - 7).Append(") ");
                            k = n - 3;
                        }
                        int nd = chain[startIdx + k];
                        int fid = bfsField[nd];
                        string fl = (fid >= 0 && fid < fieldNamePool.Count) ? fieldNamePool[fid] : "";
                        string cn = classNamesByIdx[nodeClassIdx[nd]];
                        if (k == 0) {
                            if (nodeK[nd] == 1) sb.Append("[Static] ").Append(cn);
                            else if (!string.IsNullOrEmpty(fl)) sb.Append(fl).Append(" ").Append(cn);
                            else sb.Append(cn);
                        } else {
                            if (fl == "[]") sb.Append(" -> ").Append(cn);
                            else if (fl == "<loaded class>") sb.Append(" -> [Class] ").Append(cn);
                            else if (fl.StartsWith("static ", StringComparison.Ordinal)) sb.Append(".").Append(fl.Substring(7)).Append(" -> ").Append(cn);
                            else if (!string.IsNullOrEmpty(fl)) sb.Append(".").Append(fl).Append(" -> ").Append(cn);
                            else sb.Append(" -> ").Append(cn);
                        }
                    }
                    return sb.ToString();
                };

                // Helper: find nearest meaningful owner (Static holder / App class / Middleware class) up idom or bfsParent
                Func<int, string[]> findOwner = delegate(int nd) {
                    int cur = nd;
                    for (int step = 0; step < 12; step++) {
                        int p = bfsParent[cur];
                        if (p <= 0) break;
                        int fid = bfsField[cur];
                        string fl = (fid >= 0 && fid < fieldNamePool.Count) ? fieldNamePool[fid] : "";
                        string pCls = classNamesByIdx[nodeClassIdx[p]];
                        string pOrg = classOriginByIdx[nodeClassIdx[p]];
                        if (nodeK[p] == 1 && fl.StartsWith("static ", StringComparison.Ordinal)) {
                            return new string[] { "[Static] " + pCls + "." + fl.Substring(7), pOrg, ExtractProgramName(pCls) };
                        }
                        if (pOrg == "アプリ / 業務候補" || (pOrg == "ミドルウェア / ライブラリ" && !pCls.EndsWith("ClassLoader", StringComparison.Ordinal))) {
                            string lbl = (fl != "" && fl != "[]") ? (pCls + "." + fl) : pCls;
                            return new string[] { lbl, pOrg, ExtractProgramName(pCls) };
                        }
                        cur = p;
                    }
                    int p0 = bfsParent[nd];
                    if (p0 > 0) {
                        int fid0 = bfsField[nd];
                        string fl0 = (fid0 >= 0 && fid0 < fieldNamePool.Count) ? fieldNamePool[fid0] : "";
                        string pCls0 = classNamesByIdx[nodeClassIdx[p0]];
                        string pOrg0 = classOriginByIdx[nodeClassIdx[p0]];
                        string lbl0 = (fl0 != "" && fl0 != "[]" && !fl0.StartsWith("[", StringComparison.Ordinal)) ? (pCls0 + "." + fl0) : pCls0;
                        return new string[] { lbl0, pOrg0, ExtractProgramName(pCls0) };
                    }
                    return new string[] { "(GC Root)", "JDK / 配列", "" };
                };

                // 1) Static Field Retainers (+ class-level static retained total for duplicate-loaded classes)
                Dictionary<string, PerfLeakRetainer> staticMap = new Dictionary<string, PerfLeakRetainer>(StringComparer.Ordinal);
                Dictionary<string, List<int>> classStaticNodes = new Dictionary<string, List<int>>(StringComparer.Ordinal);
                for (int i = 0; i < staticRefs.Count; i++) {
                    StaticRef sr = staticRefs[i];
                    ClassDef cd;
                    if (!classDefs.TryGetValue(sr.ClassId, out cd)) continue;
                    if (IsInfraStaticClass(cd.DecodedName)) continue;
                    int cNode = idToNode.GetOrDefault(sr.ClassId, 0);
                    int tNode = idToNode.GetOrDefault(sr.TargetId, 0);
                    if (tNode <= 0 || nodeK[tNode] == 1) continue;
                    string tCls = classNamesByIdx[nodeClassIdx[tNode]];
                    if (IsInfraTargetClass(tCls)) continue;
                    if (cNode > 0 && idom[tNode] == cNode && retained[tNode] > 0) {
                        List<int> nl;
                        if (!classStaticNodes.TryGetValue(cd.DecodedName, out nl)) {
                            nl = new List<int>(4);
                            classStaticNodes[cd.DecodedName] = nl;
                        }
                        nl.Add(tNode);
                    }
                    if (!exclusiveStaticTargets.Contains(tNode)) continue;
                    long ret = retained[tNode];
                    // Keep small baseline values: reporting and scoring apply their own thresholds.
                    // A class/field name alone cannot pair two definitions from different loaders.
                    int ownerDefinitions;
                    if (classNameDefCounts.TryGetValue(cd.DecodedName, out ownerDefinitions) && ownerDefinitions > 1) {
                        res.SkippedDuplicateStaticCount++;
                        continue;
                    }
                    string fn;
                    if (!strings.TryGetValue(sr.NameId, out fn)) fn = "field";
                    string skey = cd.DecodedName + "." + fn;
                    PerfLeakRetainer existing;
                    if (!staticMap.TryGetValue(skey, out existing) || ret > existing.RetainedBytes) {
                        PerfLeakRetainer rt = new PerfLeakRetainer();
                        rt.Key = skey;
                        rt.Kind = "Static フィールド";
                        rt.Origin = cd.Origin;
                        rt.DisplayName = "[Static] " + skey + " (" + tCls + ")";
                        rt.TargetClass = tCls;
                        rt.ProgramName = cd.ProgramName;
                        rt.ShallowBytes = nodeSh[tNode];
                        rt.RetainedBytes = ret;
                        rt.CollectionSize = nodeColSize[tNode];
                        rt.PathToRoot = formatPath(tNode);
                        staticMap[skey] = rt;
                    }
                }
                if (domEnter != null) {
                    foreach (KeyValuePair<string, List<int>> kv in classStaticNodes) {
                        List<int> nl = kv.Value;
                        nl.Sort(delegate(int a, int b) { return domEnter[a].CompareTo(domEnter[b]); });
                        long totalRet = 0;
                        int endCov = -1;
                        for (int i = 0; i < nl.Count; i++) {
                            int nd = nl[i];
                            if (domEnter[nd] > endCov) {
                                totalRet += retained[nd];
                                endCov = domEnd[nd];
                            }
                        }
                        if (totalRet > 0) res.ClassStaticRetained[kv.Key] = totalRet;
                    }
                }
                res.StaticRetainers.AddRange(staticMap.Values);
                res.StaticRetainers.Sort(delegate(PerfLeakRetainer a, PerfLeakRetainer b) {
                    int c = b.RetainedBytes.CompareTo(a.RetainedBytes);
                    return c != 0 ? c : string.CompareOrdinal(a.Key, b.Key);
                });
                const int staticPairLimit = 20000;
                if (res.StaticRetainers.Count > staticPairLimit) {
                    res.StaticRetainers.RemoveRange(staticPairLimit, res.StaticRetainers.Count - staticPairLimit);
                    res.StaticRetainersTruncated = true;
                    res.Warning += (res.Warning.Length == 0 ? "" : " ") + "Static 保持元の比較候補が上限に達しました。欠けた側の保持量は不明です。";
                }

                // 2) Top Dominator Objects (non-classloader, non-trivial retained)
                List<int> domCands = new List<int>(256);
                long domThresh = Math.Max(32768L, res.ReachableBytes / 200L); // >= 32 KB or >= 0.5% heap
                for (int i = 1; i < rpoCount; i++) {
                    int nd = rpoNodes[i];
                    if (nodeK[nd] == 1) continue;
                    if (retained[nd] < domThresh) continue;
                    string cn = classNamesByIdx[nodeClassIdx[nd]];
                    if (IsInfraTargetClass(cn)) continue;
                    // Avoid listing raw backing array when its immediate dominator is a Collection/App object with nearly the same retained size
                    int d = idom[nd];
                    if (d > 0 && nodeK[d] != 1 && (nodeK[nd] == 3 || nodeK[nd] == 4)) {
                        if (retained[d] >= retained[nd] && retained[nd] * 100L >= retained[d] * 85L) continue;
                    }
                    domCands.Add(nd);
                }
                domCands.Sort(delegate(int a, int b) { int c = retained[b].CompareTo(retained[a]); return c != 0 ? c : a.CompareTo(b); });
                int domLim = Math.Min(40, domCands.Count);
                for (int i = 0; i < domLim; i++) {
                    int nd = domCands[i];
                    string cn = classNamesByIdx[nodeClassIdx[nd]];
                    string orig = classOriginByIdx[nodeClassIdx[nd]];
                    string[] own = findOwner(nd);
                    PerfLeakRetainer rt = new PerfLeakRetainer();
                    rt.Kind = (nodeColSize[nd] > 0) ? "コレクション" : "オブジェクト";
                    rt.Origin = (orig == "アプリ / 業務候補") ? orig : own[1];
                    rt.TargetClass = cn;
                    rt.ProgramName = (orig == "アプリ / 業務候補") ? ExtractProgramName(cn) : own[2];
                    rt.DisplayName = (orig == "アプリ / 業務候補") ? cn : (own[0] + " -> " + cn);
                    rt.Key = rt.DisplayName;
                    rt.ShallowBytes = nodeSh[nd];
                    rt.RetainedBytes = retained[nd];
                    rt.CollectionSize = nodeColSize[nd];
                    rt.PathToRoot = formatPath(nd);
                    res.TopDominators.Add(rt);
                }

                // 3) Large Collections (disjoint outermost subtrees: sum both RetainedBytes and ElementCount consistently)
                Dictionary<string, PerfLeakCollection> colAgg = new Dictionary<string, PerfLeakCollection>(StringComparer.Ordinal);
                Dictionary<string, int> coveredThrough = new Dictionary<string, int>(StringComparer.Ordinal);
                Dictionary<string, long> bestSingleRet = new Dictionary<string, long>(StringComparer.Ordinal);
                // Preorder makes each dominator subtree a single contiguous interval.
                // Sum disjoint outermost subtrees within each owner/type group.
                if (domEnter != null) colNodes.Sort(delegate(int a, int b) { return domEnter[a].CompareTo(domEnter[b]); });
                for (int i = 0; i < colNodes.Count; i++) {
                    if ((i & 65535) == 0) checkGraphTime();
                    int nd = colNodes[i];
                    if (bfsParent[nd] == -1) continue;
                    string cn = classNamesByIdx[nodeClassIdx[nd]];
                    string[] own = findOwner(nd);
                    string ck = own[0] + "|" + cn;
                    int end;
                    if (coveredThrough.TryGetValue(ck, out end) && domEnter[nd] <= end) continue;
                    coveredThrough[ck] = domEnd[nd];
                    PerfLeakCollection col;
                    if (!colAgg.TryGetValue(ck, out col)) {
                        col = new PerfLeakCollection();
                        col.Key = ck;
                        col.CollectionType = cn;
                        col.OwnerLabel = own[0];
                        col.OwnerOrigin = own[1];
                        col.OwnerProgram = own[2];
                        col.ElementCount = nodeColSize[nd];
                        col.InstanceCount = 1;
                        col.RetainedBytes = retained[nd];
                        col.PathToRoot = formatPath(nd);
                        colAgg[ck] = col;
                        bestSingleRet[ck] = retained[nd];
                    } else {
                        col.ElementCount += nodeColSize[nd];
                        col.InstanceCount++;
                        col.RetainedBytes = col.RetainedBytes.GetValueOrDefault() + retained[nd];
                        if (retained[nd] > bestSingleRet[ck]) {
                            bestSingleRet[ck] = retained[nd];
                            col.PathToRoot = formatPath(nd);
                        }
                    }
                }
                res.LargeCollections.AddRange(colAgg.Values);
                res.LargeCollections.Sort(delegate(PerfLeakCollection a, PerfLeakCollection b) {
                    int c = (b.OwnerOrigin == "アプリ / 業務候補").CompareTo(a.OwnerOrigin == "アプリ / 業務候補");
                    if (c == 0) c = b.RetainedBytes.GetValueOrDefault().CompareTo(a.RetainedBytes.GetValueOrDefault());
                    if (c == 0) c = b.ElementCount.CompareTo(a.ElementCount);
                    return c != 0 ? c : string.CompareOrdinal(a.Key, b.Key);
                });
                if (res.LargeCollections.Count > 80) res.LargeCollections.RemoveRange(80, res.LargeCollections.Count - 80);

                // 4) ClassLoaders with retained sizes
                foreach (KeyValuePair<ulong, int> kv in loaderClassCounts) {
                    if (kv.Key == 0) continue; // bootstrap
                    int lNode = idToNode.GetOrDefault(kv.Key, 0);
                    string lCls = (lNode > 0) ? classNamesByIdx[nodeClassIdx[lNode]] : UnknownClassName;
                    if (lCls == UnknownClassName) lCls = "（クラス名未取得）";
                    long? lRet = (lNode > 0 && bfsParent[lNode] != -1) ? (long?)retained[lNode] : null;
                    List<string> apps;
                    string appStr = loaderAppSamples.TryGetValue(kv.Key, out apps) ? string.Join(", ", apps.ToArray()) : "";
                    if (kv.Value >= 10 || !string.IsNullOrEmpty(appStr)) {
                        PerfLeakClassLoader cl = new PerfLeakClassLoader();
                        cl.LoaderId = kv.Key;
                        cl.LoaderClass = lCls;
                        cl.LoadedClasses = kv.Value;
                        cl.RetainedBytes = lRet;
                        cl.SampleAppClasses = appStr;
                        res.ClassLoaders.Add(cl);
                    }
                }
                ranDetailedGraph = true;
                } catch (GraphBudgetException ex) {
                    // Discard incomplete graph outputs; preserve Pass 1 metadata/histogram and fall into Tier 2 streaming without re-scanning Pass 1.
                    res.StaticRetainers.Clear();
                    res.TopDominators.Clear();
                    res.LargeCollections.Clear();
                    res.ClassLoaders.Clear();
                    res.ClassStaticRetained.Clear();
                    res.StaticRetainersTruncated = false;
                    res.SkippedDuplicateStaticCount = 0;
                    res.ReachableObjects = 0;
                    res.ReachableBytes = 0;
                    foreach (PerfLeakClassStat st in res.ByClass.Values) st.RetainedBytes = 0;
                    res.IsDetailedGraph = false;
                    res.Warning = ex.Message + "ため、詳細グラフを破棄してストリーミング解析へ切り替えました。保持サイズ・参照経路は未計測です。" + (res.Warning.Length == 0 ? "" : " " + res.Warning);
                    ranDetailedGraph = false;
                } finally {
                    nodeObjIds = null; nodeClassRaw = null; nodeKind = null; nodeShallow = null;
                }
            }
            if (!ranDetailedGraph) {
                // ---------------- TIER 2: Bounded-Memory Streaming Mode (large multi-GB heaps) ----------------
                res.IsDetailedGraph = false;
                res.Mode = "大規模ヒープ向けストリーミング解析（クラス別集計・大容量コレクション・ClassLoader・到達性未計測）";
                // Streaming cannot establish strong GC-root reachability.
                res.ReachableObjects = 0;
                res.ReachableBytes = 0;
                if (droppedForObjectLimit) {
                    res.Warning += (res.Warning.Length == 0 ? "" : " ") +
                        "オブジェクト数が詳細グラフ解析の上限 (" + maxGraphObjects.ToString("N0", CultureInfo.InvariantCulture) + ") を超えたため、詳細グラフを省略してストリーミング解析へ切り替えました。保持サイズ・参照経路は未計測です。";
                }

                // Map static ref targets -> static owner label
                Dictionary<ulong, string[]> staticTargetOwner = new Dictionary<ulong, string[]>();
                for (int i = 0; i < staticRefs.Count; i++) {
                    StaticRef sr = staticRefs[i];
                    ClassDef cd;
                    if (!classDefs.TryGetValue(sr.ClassId, out cd)) continue;
                    if (IsInfraStaticClass(cd.DecodedName)) continue;
                    string fn;
                    if (!strings.TryGetValue(sr.NameId, out fn)) fn = "field";
                    if (!staticTargetOwner.ContainsKey(sr.TargetId)) {
                        staticTargetOwner[sr.TargetId] = new string[] { "[Static] " + cd.DecodedName + "." + fn, cd.Origin, cd.ProgramName };
                    }
                }

                Dictionary<string, PerfLeakCollection> colAgg = new Dictionary<string, PerfLeakCollection>(StringComparer.Ordinal);
                Dictionary<ulong, string> loaderClassName = new Dictionary<ulong, string>();
                Action<string[], string, int> addLargeCollection = delegate(string[] stOwn, string colType, int csz) {
                    string ownLbl = (stOwn != null) ? stOwn[0] : "(インスタンス保持・大規模ヒープ)";
                    string ck = ownLbl + "|" + colType;
                    PerfLeakCollection col;
                    if (!colAgg.TryGetValue(ck, out col)) {
                        col = new PerfLeakCollection();
                        col.Key = ck;
                        col.CollectionType = colType;
                        col.OwnerLabel = ownLbl;
                        col.OwnerOrigin = (stOwn != null) ? stOwn[1] : "ミドルウェア / ライブラリ";
                        col.OwnerProgram = (stOwn != null) ? stOwn[2] : "";
                        col.ElementCount = csz;
                        col.InstanceCount = 1;
                        col.RetainedBytes = null;
                        colAgg[ck] = col;
                    } else {
                        col.InstanceCount++;
                        if (csz <= col.ElementCount) return;
                        col.ElementCount = csz;
                    }
                    col.PathToRoot = ownLbl + " -> " + colType + " (最大要素数 " + csz.ToString("N0", CultureInfo.InvariantCulture) + "・保持量未計測)";
                };

                if (pass2Completed) {
                    // 詳細グラフのための 2 回目の読み込みは終わっているため、その値から作る (ノード番号の順 = ファイルの出現順)
                    Dictionary<int, string[]> staticNodeOwner = new Dictionary<int, string[]>();
                    foreach (KeyValuePair<ulong, string[]> kv in staticTargetOwner) {
                        int tNode = idToNode.GetOrDefault(kv.Key, 0);
                        if (tNode > 0) staticNodeOwner[tNode] = kv.Value;
                    }
                    colNodes.Sort();
                    for (int i = 0; i < colNodes.Count; i++) {
                        int nd = colNodes[i];
                        if (nodeColSize[nd] < 500) continue;
                        string[] stOwn;
                        staticNodeOwner.TryGetValue(nd, out stOwn);
                        addLargeCollection(stOwn, classNamesByIdx[nodeClassIdx[nd]], nodeColSize[nd]);
                    }
                    foreach (ulong loaderId in loaderClassCounts.Keys) {
                        int lNode = idToNode.GetOrDefault(loaderId, 0);
                        if (lNode > 0 && nodeK[lNode] == 2) loaderClassName[loaderId] = classNamesByIdx[nodeClassIdx[lNode]];
                    }
                } else {
                bool gz2;
                byte[] instBuf = new byte[4096];
                List<KeyValuePair<ulong, ulong>> cowRefs2 = null;
                List<ChmPending> chmPending2 = null;
                Dictionary<ulong, int> objArrLen2 = null;
                Dictionary<ulong, long> counterCellVal2 = null;
                Dictionary<ulong, ulong[]> counterCellArrays2 = null;
                res.FullReads++;
                using (FastReader r = new FastReader(OpenHprofStream(path, content, out gz2), 262144)) {
                    r.ReadNullTerminatedAscii(64);
                    r.ReadU4();
                    r.ReadU8();
                    try {
                        while (true) {
                            int tag = r.ReadU1OrEof();
                            if (tag < 0) break;
                            r.ReadU4();
                            long recLen = (long)r.ReadU4();
                            if (tag != 0x0C && tag != 0x1C) { r.Skip(recLen); continue; }
                            long endPos = r.BytesRead + recLen;
                            while (r.BytesRead < endPos) {
                                byte sub = r.ReadU1();
                                if (sub == 0xFF || sub == 0x05 || sub == 0x07) { r.Skip(idSize); }
                                else if (sub == 0x01) { r.Skip((long)idSize * 2L); }
                                else if (sub == 0x02 || sub == 0x03 || sub == 0x08) { r.Skip((long)idSize + 8L); }
                                else if (sub == 0x04 || sub == 0x06) { r.Skip((long)idSize + 4L); }
                                else if (sub == 0x20) {
                                    r.Skip((long)idSize * 7L + 8L);
                                    ushort cpCnt = r.ReadU2();
                                    for (int i = 0; i < cpCnt; i++) { r.Skip(2); byte t = r.ReadU1(); r.Skip(HprofTypeSize(t, idSize)); }
                                    ushort stCnt = r.ReadU2();
                                    for (int i = 0; i < stCnt; i++) { r.Skip(idSize); byte t = r.ReadU1(); r.Skip(HprofTypeSize(t, idSize)); }
                                    ushort ifCnt = r.ReadU2();
                                    r.Skip((long)ifCnt * ((long)idSize + 1L));
                                } else if (sub == 0x21) {
                                    ulong oid = r.ReadId(idSize);
                                    r.Skip(4);
                                    ulong cid = r.ReadId(idSize);
                                    int nbytes = (int)r.ReadU4();
                                    ClassDef cd;
                                    bool hasCd = classDefs.TryGetValue(cid, out cd);
                                    if (hasCd && loaderClassCounts.ContainsKey(oid)) {
                                        loaderClassName[oid] = cd.DecodedName;
                                    }
                                    if (hasCd && nbytes > 0 && ((cd.IsCollection && (cd.ColSizeOffset >= 0 || cd.ColArrayOffset >= 0)) || (cd.IsCounterCell && cd.CounterCellValueOffset >= 0))) {
                                        if (nbytes > instBuf.Length) instBuf = new byte[nbytes];
                                        r.ReadExact(instBuf, 0, nbytes);
                                        if (cd.IsCounterCell && cd.CounterCellValueOffset >= 0 && cd.CounterCellValueOffset + 8 <= nbytes) {
                                            if (counterCellVal2 == null) counterCellVal2 = new Dictionary<ulong, long>();
                                            counterCellVal2[oid] = ReadBigEndianI8(instBuf, cd.CounterCellValueOffset);
                                        }
                                        if (cd.IsCollection) {
                                            if (cd.ColArrayOffset >= 0 && cd.ColArrayOffset + idSize <= nbytes) {
                                                ulong arrId = ReadBigEndianId(instBuf, cd.ColArrayOffset, idSize);
                                                if (arrId != 0) {
                                                    if (cowRefs2 == null) cowRefs2 = new List<KeyValuePair<ulong, ulong>>();
                                                    cowRefs2.Add(new KeyValuePair<ulong, ulong>(oid, arrId));
                                                }
                                            } else if (cd.ColSizeOffset >= 0) {
                                                long lv = 0;
                                                bool hasVal = false;
                                                if (cd.ColSizeIsLong && cd.ColSizeOffset + 8 <= nbytes) {
                                                    lv = ReadBigEndianI8(instBuf, cd.ColSizeOffset);
                                                    hasVal = true;
                                                } else if (!cd.ColSizeIsLong && cd.ColSizeOffset + 4 <= nbytes) {
                                                    lv = ReadBigEndianI4(instBuf, cd.ColSizeOffset);
                                                    hasVal = true;
                                                }
                                                if (hasVal) {
                                                    ulong cellsId = (cd.ColCellsOffset >= 0 && cd.ColCellsOffset + idSize <= nbytes) ? ReadBigEndianId(instBuf, cd.ColCellsOffset, idSize) : 0UL;
                                                    if (cellsId != 0) {
                                                        if (chmPending2 == null) chmPending2 = new List<ChmPending>();
                                                        chmPending2.Add(new ChmPending { ObjId = oid, BaseCount = lv, CellsArrayId = cellsId });
                                                    } else {
                                                        int csz = lv > int.MaxValue ? int.MaxValue : (lv < 0 ? 0 : (int)lv);
                                                        if (csz >= 500) {
                                                            string[] stOwn;
                                                            staticTargetOwner.TryGetValue(oid, out stOwn);
                                                            addLargeCollection(stOwn, cd.DecodedName, csz);
                                                        }
                                                    }
                                                }
                                            }
                                        }
                                    } else {
                                        r.Skip(nbytes);
                                    }
                                } else if (sub == 0x22) {
                                    ulong oid = r.ReadId(idSize);
                                    r.Skip(4);
                                    uint nelem = r.ReadU4();
                                    ulong arrayClassId = r.ReadId(idSize);
                                    if (nelem >= 500) {
                                        if (objArrLen2 == null) objArrLen2 = new Dictionary<ulong, int>();
                                        objArrLen2[oid] = nelem > (uint)int.MaxValue ? int.MaxValue : (int)nelem;
                                    }
                                    int aci;
                                    bool isCounterCellArr = nelem > 0 && arrayClassIdToIdx.TryGetValue(arrayClassId, out aci) && classNamesByIdx[aci] == "java.util.concurrent.ConcurrentHashMap$CounterCell[]";
                                    if (isCounterCellArr) {
                                        ulong[] cellElems = new ulong[nelem];
                                        for (uint i = 0; i < nelem; i++) cellElems[i] = r.ReadId(idSize);
                                        if (counterCellArrays2 == null) counterCellArrays2 = new Dictionary<ulong, ulong[]>();
                                        counterCellArrays2[oid] = cellElems;
                                    } else {
                                        r.Skip((long)nelem * (long)idSize);
                                    }
                                } else if (sub == 0x23) {
                                    r.Skip((long)idSize + 4L);
                                    uint nelem = r.ReadU4();
                                    byte et = r.ReadU1();
                                    r.Skip((long)nelem * (long)HprofTypeSize(et, idSize));
                                } else {
                                    long remSeg = endPos - r.BytesRead;
                                    if (remSeg > 0) r.Skip(remSeg);
                                    break;
                                }
                            }
                        }
                        r.CheckGzipTrailer();
                    } catch (EndOfStreamException) {
                        throw new InvalidDataException("HPROF の 2 回目の読み込み中にデータが途中で切れました");
                    }
                }
                if (cowRefs2 != null && objArrLen2 != null) {
                    for (int i = 0; i < cowRefs2.Count; i++) {
                        int len;
                        if (objArrLen2.TryGetValue(cowRefs2[i].Value, out len) && len >= 500) {
                            string[] stOwn;
                            staticTargetOwner.TryGetValue(cowRefs2[i].Key, out stOwn);
                            addLargeCollection(stOwn, "java.util.concurrent.CopyOnWriteArrayList", len);
                        }
                    }
                }
                if (chmPending2 != null) {
                    for (int i = 0; i < chmPending2.Count; i++) {
                        ChmPending cp = chmPending2[i];
                        long sum = cp.BaseCount;
                        ulong[] elems;
                        if (counterCellArrays2 != null && counterCellVal2 != null && counterCellArrays2.TryGetValue(cp.CellsArrayId, out elems)) {
                            for (int j = 0; j < elems.Length; j++) {
                                long cv;
                                if (elems[j] != 0 && counterCellVal2.TryGetValue(elems[j], out cv)) sum += cv;
                            }
                        }
                        int csz = sum > int.MaxValue ? int.MaxValue : (sum < 0 ? 0 : (int)sum);
                        if (csz >= 500) {
                            string[] stOwn;
                            staticTargetOwner.TryGetValue(cp.ObjId, out stOwn);
                            addLargeCollection(stOwn, "java.util.concurrent.ConcurrentHashMap", csz);
                        }
                    }
                }
                }

                res.LargeCollections.AddRange(colAgg.Values);
                res.LargeCollections.Sort(delegate(PerfLeakCollection a, PerfLeakCollection b) {
                    int c = (b.OwnerOrigin == "アプリ / 業務候補").CompareTo(a.OwnerOrigin == "アプリ / 業務候補");
                    if (c == 0) c = b.RetainedBytes.GetValueOrDefault().CompareTo(a.RetainedBytes.GetValueOrDefault());
                    if (c == 0) c = b.ElementCount.CompareTo(a.ElementCount);
                    return c != 0 ? c : string.CompareOrdinal(a.Key, b.Key);
                });
                if (res.LargeCollections.Count > 80) res.LargeCollections.RemoveRange(80, res.LargeCollections.Count - 80);

                foreach (KeyValuePair<ulong, int> kv in loaderClassCounts) {
                    if (kv.Key == 0) continue;
                    List<string> apps;
                    string appStr = loaderAppSamples.TryGetValue(kv.Key, out apps) ? string.Join(", ", apps.ToArray()) : "";
                    if (kv.Value >= 10 || !string.IsNullOrEmpty(appStr)) {
                        string resolvedName;
                        PerfLeakClassLoader cl = new PerfLeakClassLoader();
                        cl.LoaderId = kv.Key;
                        cl.LoaderClass = (loaderClassName.TryGetValue(kv.Key, out resolvedName) && resolvedName != UnknownClassName) ? resolvedName : "（クラス名未取得）";
                        cl.LoadedClasses = kv.Value;
                        cl.RetainedBytes = null;
                        cl.SampleAppClasses = appStr;
                        res.ClassLoaders.Add(cl);
                    }
                }
            }

            res.ClassLoaders.Sort(delegate(PerfLeakClassLoader a, PerfLeakClassLoader b) {
                int c = b.RetainedBytes.GetValueOrDefault().CompareTo(a.RetainedBytes.GetValueOrDefault());
                if (c == 0) c = b.LoadedClasses.CompareTo(a.LoadedClasses);
                return c != 0 ? c : a.LoaderId.CompareTo(b.LoaderId);
            });
            if (res.ClassLoaders.Count > 25) res.ClassLoaders.RemoveRange(25, res.ClassLoaders.Count - 25);

            res.Valid = true;
        } catch (Exception ex) {
            res.Warning = "ヒープダンプの解析に失敗しました: " + ex.Message;
        }
        return res;
    }
}

public sealed class HeapGcClockWindow {
    public long First, Last;
    public bool Utc;
    public bool AnchoredFromZip;
    public int? LocalOffset;
    public long? Boot;
    public int GcCount;
    public int FullGcCount;
    public int EvacFailCount;
    public double FirstHeapAfterMb = double.NaN;
    public double LastHeapAfterMb = double.NaN;
    public double MinHeapAfterMb = double.NaN;
    public double MaxHeapAfterMb = double.NaN;
    public double HeapCapacityMb = double.NaN;
}

public sealed class HeapGcClockEvidence {
    public readonly List<HeapGcClockWindow> Windows = new List<HeapGcClockWindow>();
    public long Chars;
    public bool Incomplete;
    public bool SawUnsupportedTimestamp;
    public bool SawUptimeOnlyGc;

    private sealed class UptimeRun {
        public double FirstUptimeMs;
        public double LastUptimeMs;
        public int GcCount;
        public int FullGcCount;
        public int EvacFailCount;
        public double FirstHeapAfterMb = double.NaN;
        public double LastHeapAfterMb = double.NaN;
        public double MinHeapAfterMb = double.NaN;
        public double MaxHeapAfterMb = double.NaN;
        public double HeapCapacityMb = double.NaN;
    }

    private readonly long _charLimit;
    private readonly List<UptimeRun> _uptimeRuns = new List<UptimeRun>();
    private bool _uptimeRestartPending;
    private bool _inLegacyEvent;
    private bool _legacyFull;
    private bool _legacyRecordedHeap;
    private HeapGcClockWindow _legacyWin;
    private UptimeRun _legacyRun;

    private const long Epoch = 621355968000000000L;
    private static readonly Regex Unified = new Regex(@"^(?<d>(?:\[[^\]\r\n]{1,96}\]){1,16})\s*GC\([0-9]+\)", RegexOptions.CultureInvariant | RegexOptions.Compiled);
    private static readonly Regex UnifiedUsing = new Regex(@"^(?:\[[^\]\r\n]{1,96}\]){1,16}\s*Using (?:G1|Parallel|Serial|Concurrent Mark Sweep|The Z Garbage Collector|Shenandoah|Epsilon)\b", RegexOptions.CultureInvariant | RegexOptions.Compiled);
    private static readonly Regex LegacyGc = new Regex(@"^(?:(?<iso>[0-9]{4}-[0-9]{2}-[0-9]{2}T[0-9]{2}:[0-9]{2}:[0-9]{2}(?:[.,][0-9]{1,9})?(?:Z|[+-][0-9]{2}:?[0-9]{2})?):\s*)?(?:(?<up>[0-9]+(?:[.,][0-9]+)?):\s*)?(?<rest>\[(?:Full\s+)?GC\b.*)$", RegexOptions.CultureInvariant | RegexOptions.Compiled);
    private static readonly Regex Token = new Regex(@"\[([^\]]+)\]", RegexOptions.CultureInvariant | RegexOptions.Compiled);
    private static readonly Regex Iso = new Regex(@"^(?<wall>[0-9]{4}-[0-9]{2}-[0-9]{2}T[0-9]{2}:[0-9]{2}:[0-9]{2})(?:[.,](?<frac>[0-9]{1,9}))?(?<zone>Z|[+-][0-9]{2}:?[0-9]{2})?$", RegexOptions.CultureInvariant | RegexOptions.Compiled);
    private static readonly Regex TimeNum = new Regex(@"^(?<n>[0-9]+(?:[.,][0-9]+)?)(?<unit>ms|ns|s)$", RegexOptions.CultureInvariant | RegexOptions.Compiled);
    private static readonly Regex HeapTransition = new Regex(@"(?<before>[0-9]+(?:\.[0-9]+)?)(?<bu>[BKMG])->(?<after>[0-9]+(?:\.[0-9]+)?)(?<au>[BKMG])\((?<cap>[0-9]+(?:\.[0-9]+)?)(?<cu>[BKMG])\)", RegexOptions.CultureInvariant | RegexOptions.Compiled);
    // ZGC のサイクルの行 (Garbage Collection / Major Collection / Minor Collection): 括弧内は容量ではなく使用率
    private static readonly Regex ZHeapTransition = new Regex(@"(?<before>[0-9]+)(?<bu>[BKMG])\([0-9]+%\)->(?<after>[0-9]+)(?<au>[BKMG])\([0-9]+%\)", RegexOptions.CultureInvariant | RegexOptions.Compiled);
    private static readonly string[] SummaryHeads = new string[] { "Pause ", "Concurrent ", "Garbage Collection ", "Major Collection ", "Minor Collection " };
    private static readonly Regex LegacyG1Heap = new Regex(@"Heap:\s*(?<before>[0-9]+(?:\.[0-9]+)?)(?<bu>[BKMG])\([0-9]+(?:\.[0-9]+)?[BKMG]\)->(?<after>[0-9]+(?:\.[0-9]+)?)(?<au>[BKMG])\((?<cap>[0-9]+(?:\.[0-9]+)?)(?<cu>[BKMG])\)", RegexOptions.CultureInvariant | RegexOptions.Compiled);

    public HeapGcClockEvidence() : this(long.MaxValue) { }

    public HeapGcClockEvidence(long charLimit) {
        _charLimit = charLimit > 0 ? charLimit : 0;
    }

    private static double ToMb(string val, string unit) {
        double v;
        if (!double.TryParse(val, NumberStyles.AllowDecimalPoint, CultureInfo.InvariantCulture, out v)) return double.NaN;
        if (unit == "G") return v * 1024.0;
        if (unit == "M") return v;
        if (unit == "K") return v / 1024.0;
        if (unit == "B") return v / (1024.0 * 1024.0);
        return double.NaN;
    }

    private static bool TryParseIsoMatch(Match t, ref long wall, ref long isoUtc, ref int? localOffset) {
        if (!t.Success) return false;
        DateTime ts;
        if (!DateTime.TryParseExact(t.Groups["wall"].Value, "yyyy-MM-dd'T'HH:mm:ss", CultureInfo.InvariantCulture, DateTimeStyles.None, out ts)) return true;
        string frac = t.Groups["frac"].Value;
        if (frac.Length > 0) ts = ts.AddTicks(int.Parse(frac.PadRight(7, '0').Substring(0, 7), CultureInfo.InvariantCulture));
        string zone = t.Groups["zone"].Value;
        if (zone.Length == 0) { if (wall == 0) wall = ts.Ticks; return true; }
        int mins = 0;
        if (zone != "Z") {
            string z = zone.Replace(":", "");
            int hh = int.Parse(z.Substring(1, 2), CultureInfo.InvariantCulture);
            int mm = int.Parse(z.Substring(3, 2), CultureInfo.InvariantCulture);
            if (hh > 14 || mm > 59 || (hh == 14 && mm != 0)) return true;
            mins = (z[0] == '-' ? -1 : 1) * (hh * 60 + mm);
        }
        long v = ts.Ticks - (long)mins * TimeSpan.TicksPerMinute;
        if (v <= 0 || v > DateTime.MaxValue.Ticks) return true;
        if (isoUtc != 0 && Math.Abs(isoUtc - v) > TimeSpan.TicksPerMillisecond) return false;
        isoUtc = v;
        // A Z / zero-offset log may use utctime independently of the container TZ.
        if (mins != 0) {
            if (localOffset.HasValue && localOffset.Value != mins) return false;
            localOffset = mins;
        }
        return true;
    }

    private static bool TryParseIso(string text, ref long wall, ref long isoUtc, ref int? localOffset) {
        return TryParseIsoMatch(Iso.Match(text), ref wall, ref isoUtc, ref localOffset);
    }

    private static string ExtractOuterLegacyText(string rest) {
        StringBuilder sb = new StringBuilder(rest.Length);
        int depth = 0;
        for (int i = 0; i < rest.Length; i++) {
            char c = rest[i];
            if (c == '[') {
                depth++;
                continue;
            }
            if (c == ']') {
                depth--;
                if (depth <= 0) break;
                continue;
            }
            if (depth == 1) sb.Append(c);
        }
        return sb.ToString();
    }

    private static bool ReadTime(string line, out long ticks, out bool utc, out int? localOffset, out long? boot, out double uptimeMs, out bool summary, out bool sawGcLine, out bool conflict) {
        ticks = 0; utc = false; localOffset = null; boot = null; uptimeMs = -1; summary = false; sawGcLine = false; conflict = false;
        Match h = Unified.Match(line);
        if (!h.Success) return false;
        sawGcLine = true;        // GC(n) が付くのは GC のログだけ
        long wall = 0, isoUtc = 0, epochUtc = 0;
        bool tagged = false;
        int uptimePrio = 0;      // 3=s, 2=ms, 1=ns (複数 ns は timenanos と uptimenanos 混在時に小さい方を uptime とみなす)
        foreach (Match d in Token.Matches(h.Groups["d"].Value)) {
            string text = d.Groups[1].Value.Trim();
            if (text == "gc" || text.StartsWith("gc,", StringComparison.Ordinal)) { tagged = true; summary = text == "gc"; continue; }
            Match isoM = Iso.Match(text);
            if (isoM.Success) {
                if (!TryParseIsoMatch(isoM, ref wall, ref isoUtc, ref localOffset)) { conflict = true; return false; }
                continue;
            }
            Match n = TimeNum.Match(text);
            if (!n.Success) continue;
            string unit = n.Groups["unit"].Value;
            string num = n.Groups["n"].Value.Replace(',', '.');
            long l;
            if (long.TryParse(num, NumberStyles.None, CultureInfo.InvariantCulture, out l)) {
                long v = 0;
                if (unit == "ms" && l >= 100000000000L && l <= 253402300799999L) v = Epoch + l * TimeSpan.TicksPerMillisecond;
                // 2000-01-01T00:00:00Z 以上をエポック ns とみなし、数年のホスト稼働時間 (timenanos) と衝突しにくくする
                if (unit == "ns" && l >= 946684800000000000L && l <= 2534023007999999999L) v = Epoch + l / 100;
                if (v > 0) {
                    if (epochUtc != 0 && Math.Abs(epochUtc - v) > TimeSpan.TicksPerMillisecond) { conflict = true; return false; }
                    epochUtc = v; continue;
                }
            }
            double u;
            if (double.TryParse(num, NumberStyles.AllowDecimalPoint, CultureInfo.InvariantCulture, out u)) {
                u *= unit == "s" ? 1000 : (unit == "ns" ? 0.000001 : 1);
                int prio = unit == "s" ? 3 : (unit == "ms" ? 2 : 1);
                if (u >= 0 && u <= 3153600000000d) {
                    if (uptimeMs < 0 || prio > uptimePrio || (prio == 1 && uptimePrio == 1 && u < uptimeMs)) {
                        uptimeMs = u;
                        uptimePrio = prio;
                    }
                }
            }
        }
        // デコレーターにタグがないログ (JBoss EAP 8.1 の既定 time,uptimemillis など) では、本文の書き出しで要約行かどうかを判断する
        if (!tagged) summary = IsSummaryMessage(line, h.Length);
        if (isoUtc != 0 && epochUtc != 0 && Math.Abs(isoUtc - epochUtc) > TimeSpan.TicksPerSecond) { conflict = true; return false; }
        ticks = isoUtc != 0 ? isoUtc : (epochUtc != 0 ? epochUtc : wall);
        utc = isoUtc != 0 || epochUtc != 0;
        if (ticks <= 0) return false;
        if (uptimeMs >= 0) boot = ticks - (long)(uptimeMs * TimeSpan.TicksPerMillisecond);
        return true;
    }

    // GC(n) の後ろが、ヒープ全体の使用量の推移を含み得る行 (停止・並行処理・ZGC のサイクル) か。領域ごとの内訳の行 (Metaspace: など) は含めない
    private static bool IsSummaryMessage(string line, int start) {
        while (start < line.Length && line[start] == ' ') start++;
        foreach (string head in SummaryHeads) {
            if (string.CompareOrdinal(line, start, head, 0, head.Length) == 0) return true;
        }
        return false;
    }

    private static Match MatchHeap(string line, bool summary) {
        if (!summary) return Match.Empty;
        Match m = HeapTransition.Match(line);
        return m.Success ? m : ZHeapTransition.Match(line);
    }

    private HeapGcClockWindow GetOrCreateWindow(long ticks, bool utc, int? offset, long? boot, out bool isLatest) {
        HeapGcClockWindow w = Windows.Count == 0 ? null : Windows[Windows.Count - 1];
        bool sameBoot = w != null && (!w.Boot.HasValue || !boot.HasValue || Math.Abs(w.Boot.Value - boot.Value) <= 3 * TimeSpan.TicksPerSecond);
        bool minorJitter = w != null && ticks < w.Last && (w.Last - ticks) <= 2 * TimeSpan.TicksPerSecond && sameBoot;
        // Do not join observations across JVM restarts, changed clocks or a large backwards wall clock jump.
        if (w == null || w.Utc != utc || w.LocalOffset != offset || !sameBoot || (ticks < w.Last && !minorJitter)) {
            if (Windows.Count >= 128) { Incomplete = true; isLatest = false; return null; }
            w = new HeapGcClockWindow { First = ticks, Last = ticks, Utc = utc, LocalOffset = offset, Boot = boot };
            Windows.Add(w);
            isLatest = true;
        } else {
            isLatest = ticks >= w.Last;
            if (ticks < w.First) w.First = ticks;
            if (ticks > w.Last) w.Last = ticks;
            if (!w.Boot.HasValue) w.Boot = boot;
        }
        return w;
    }

    private UptimeRun GetOrCreateUptimeRun(double uptimeMs) {
        SawUptimeOnlyGc = true;
        UptimeRun run = _uptimeRuns.Count == 0 ? null : _uptimeRuns[_uptimeRuns.Count - 1];
        if (run == null || _uptimeRestartPending || uptimeMs + 5000.0 < run.LastUptimeMs) {
            _uptimeRestartPending = false;
            if (_uptimeRuns.Count >= 128) { Incomplete = true; return null; }
            run = new UptimeRun { FirstUptimeMs = uptimeMs, LastUptimeMs = uptimeMs };
            _uptimeRuns.Add(run);
        } else {
            if (uptimeMs > run.LastUptimeMs) run.LastUptimeMs = uptimeMs;
        }
        return run;
    }

    private static void RecordHeapStats(HeapGcClockWindow w, UptimeRun run, bool isFull, double afterMb, double capMb, bool isLatest) {
        if (w != null) {
            w.GcCount++;
            if (isFull) w.FullGcCount++;
            if (!double.IsNaN(afterMb)) {
                if (double.IsNaN(w.FirstHeapAfterMb)) w.FirstHeapAfterMb = afterMb;
                if (isLatest || double.IsNaN(w.LastHeapAfterMb)) w.LastHeapAfterMb = afterMb;
                if (double.IsNaN(w.MinHeapAfterMb) || afterMb < w.MinHeapAfterMb) w.MinHeapAfterMb = afterMb;
                if (double.IsNaN(w.MaxHeapAfterMb) || afterMb > w.MaxHeapAfterMb) w.MaxHeapAfterMb = afterMb;
            }
            if (!double.IsNaN(capMb)) {
                if (double.IsNaN(w.HeapCapacityMb) || capMb > w.HeapCapacityMb) w.HeapCapacityMb = capMb;
            }
        } else if (run != null) {
            run.GcCount++;
            if (isFull) run.FullGcCount++;
            if (!double.IsNaN(afterMb)) {
                if (double.IsNaN(run.FirstHeapAfterMb)) run.FirstHeapAfterMb = afterMb;
                if (isLatest || double.IsNaN(run.LastHeapAfterMb)) run.LastHeapAfterMb = afterMb;
                if (double.IsNaN(run.MinHeapAfterMb) || afterMb < run.MinHeapAfterMb) run.MinHeapAfterMb = afterMb;
                if (double.IsNaN(run.MaxHeapAfterMb) || afterMb > run.MaxHeapAfterMb) run.MaxHeapAfterMb = afterMb;
            }
            if (!double.IsNaN(capMb)) {
                if (double.IsNaN(run.HeapCapacityMb) || capMb > run.HeapCapacityMb) run.HeapCapacityMb = capMb;
            }
        }
    }

    private static void RecordEvacFail(HeapGcClockWindow w, UptimeRun run) {
        if (w != null) w.EvacFailCount++;
        else if (run != null) run.EvacFailCount++;
    }

    private void Observe(string line) {
        if (string.IsNullOrEmpty(line)) return;
        char c0 = line[0];

        // JDK 8 multi-line G1 continuation lines (indented)
        if (_inLegacyEvent && (c0 == ' ' || c0 == '\t')) {
            if (line.IndexOf("Evacuation Failure", StringComparison.OrdinalIgnoreCase) >= 0 ||
                    line.IndexOf("to-space exhausted", StringComparison.OrdinalIgnoreCase) >= 0) {
                RecordEvacFail(_legacyWin, _legacyRun);
            }
            if (!_legacyRecordedHeap && line.IndexOf("Heap:", StringComparison.Ordinal) >= 0) {
                Match g1m = LegacyG1Heap.Match(line);
                if (g1m.Success) {
                    double afterMb = ToMb(g1m.Groups["after"].Value, g1m.Groups["au"].Value);
                    double capMb = ToMb(g1m.Groups["cap"].Value, g1m.Groups["cu"].Value);
                    RecordHeapStats(_legacyWin, _legacyRun, _legacyFull, afterMb, capMb, true);
                    _legacyRecordedHeap = true;
                }
            }
            if (line.IndexOf("[Times:", StringComparison.Ordinal) >= 0) {
                _inLegacyEvent = false;
                _legacyWin = null;
                _legacyRun = null;
            }
            return;
        }

        // Unified GC lines (starting with '[')
        if (c0 == '[') {
            _inLegacyEvent = false; _legacyWin = null; _legacyRun = null;
            long ticks;
            bool utc;
            int? offset;
            long? boot;
            double uptimeMs;
            bool summary;
            bool sawGcLine;
            bool conflict;
            if (ReadTime(line, out ticks, out utc, out offset, out boot, out uptimeMs, out summary, out sawGcLine, out conflict)) {
                bool isLatest;
                HeapGcClockWindow w = GetOrCreateWindow(ticks, utc, offset, boot, out isLatest);
                if (w == null) return;
                if (line.IndexOf("Evacuation Failure", StringComparison.OrdinalIgnoreCase) >= 0 ||
                        line.IndexOf("to-space exhausted", StringComparison.OrdinalIgnoreCase) >= 0) {
                    w.EvacFailCount++;
                }
                // Only the [gc] summary line carries the whole-heap transition; [gc,metaspace] / [gc,heap]
                // (JDK 11: "Metaspace: 6K->6K(1056768K)", "PSYoungGen: ...") would double count and skew the trend.
                Match hm = MatchHeap(line, summary);
                if (hm.Success) {
                    bool isFull = line.IndexOf("Pause Full", StringComparison.OrdinalIgnoreCase) >= 0;
                    RecordHeapStats(w, null, isFull,
                        ToMb(hm.Groups["after"].Value, hm.Groups["au"].Value),
                        ToMb(hm.Groups["cap"].Value, hm.Groups["cu"].Value), isLatest);
                }
                return;
            }
            if (sawGcLine) {
                if (!conflict && uptimeMs >= 0) {
                    UptimeRun run = GetOrCreateUptimeRun(uptimeMs);
                    if (run == null) return;
                    if (line.IndexOf("Evacuation Failure", StringComparison.OrdinalIgnoreCase) >= 0 ||
                            line.IndexOf("to-space exhausted", StringComparison.OrdinalIgnoreCase) >= 0) {
                        run.EvacFailCount++;
                    }
                    Match hm = MatchHeap(line, summary);
                    if (hm.Success) {
                        bool isFull = line.IndexOf("Pause Full", StringComparison.OrdinalIgnoreCase) >= 0;
                        RecordHeapStats(null, run, isFull,
                            ToMb(hm.Groups["after"].Value, hm.Groups["au"].Value),
                            ToMb(hm.Groups["cap"].Value, hm.Groups["cu"].Value), true);
                    }
                } else {
                    SawUnsupportedTimestamp = true;
                }
                return;
            }
            // Detect JVM restart in uptime-only Unified GC logs (e.g. [0.003s][info][gc] Using G1, or [0.003s] Using G1 without tags)
            if (_uptimeRuns.Count > 0 && line.IndexOf("Using ", StringComparison.Ordinal) >= 0 && UnifiedUsing.IsMatch(line)) {
                _uptimeRestartPending = true;
            }
            // JDK 8 GC line with neither timestamp nor uptime
            if (line.StartsWith("[GC ", StringComparison.Ordinal) || line.StartsWith("[Full GC ", StringComparison.Ordinal)) {
                SawUnsupportedTimestamp = true;
            }
            return;
        }

        // JDK 8 Legacy GC lines (starting with digit: ISO date or uptime seconds)
        if (c0 >= '0' && c0 <= '9') {
            Match lm = LegacyGc.Match(line);
            if (!lm.Success) return;
            _inLegacyEvent = false; _legacyWin = null; _legacyRun = null;

            string isoText = lm.Groups["iso"].Value;
            string upText = lm.Groups["up"].Value;
            string rest = lm.Groups["rest"].Value;
            long wall = 0, isoUtc = 0;
            int? localOffset = null;
            if (isoText.Length > 0) {
                if (!TryParseIso(isoText, ref wall, ref isoUtc, ref localOffset)) return;
            }
            double uptimeMs = -1;
            if (upText.Length > 0) {
                double uSec;
                if (double.TryParse(upText.Replace(',', '.'), NumberStyles.AllowDecimalPoint, CultureInfo.InvariantCulture, out uSec) &&
                        uSec >= 0 && uSec <= 3153600000.0) {
                    uptimeMs = uSec * 1000.0;
                }
            }
            long ticks = isoUtc != 0 ? isoUtc : wall;
            bool utc = isoUtc != 0;
            HeapGcClockWindow targetWin = null;
            UptimeRun targetRun = null;
            bool legacyIsLatest = true;
            if (ticks > 0) {
                long? boot = uptimeMs >= 0 ? (long?)(ticks - (long)(uptimeMs * TimeSpan.TicksPerMillisecond)) : null;
                targetWin = GetOrCreateWindow(ticks, utc, localOffset, boot, out legacyIsLatest);
                if (targetWin == null) return;
            } else if (uptimeMs >= 0) {
                targetRun = GetOrCreateUptimeRun(uptimeMs);
                if (targetRun == null) return;
            } else {
                SawUnsupportedTimestamp = true;
                return;
            }

            if (rest.IndexOf("Evacuation Failure", StringComparison.OrdinalIgnoreCase) >= 0 ||
                    rest.IndexOf("to-space exhausted", StringComparison.OrdinalIgnoreCase) >= 0) {
                RecordEvacFail(targetWin, targetRun);
            }
            bool isConcurrent = rest.StartsWith("[GC concurrent-", StringComparison.OrdinalIgnoreCase);
            if (isConcurrent) return;

            bool isFull = rest.StartsWith("[Full GC", StringComparison.Ordinal) ||
                rest.IndexOf("(full)", StringComparison.OrdinalIgnoreCase) >= 0;
            string outer = ExtractOuterLegacyText(rest);
            Match hm = HeapTransition.Match(outer);
            if (hm.Success) {
                RecordHeapStats(targetWin, targetRun, isFull,
                    ToMb(hm.Groups["after"].Value, hm.Groups["au"].Value),
                    ToMb(hm.Groups["cap"].Value, hm.Groups["cu"].Value), legacyIsLatest);
                _legacyRecordedHeap = true;
            } else {
                _legacyRecordedHeap = false;
            }
            if (rest.IndexOf("[Times:", StringComparison.Ordinal) < 0) {
                _inLegacyEvent = true;
                _legacyFull = isFull;
                _legacyWin = targetWin;
                _legacyRun = targetRun;
            }
        }
    }

    public void FeedLine(string line) {
        if (Incomplete) return;
        long add = (line == null ? 0L : (long)line.Length) + 1L;
        if (Chars >= _charLimit) {
            Incomplete = true;
            return;
        }
        if (Chars + add > _charLimit) {
            Chars = _charLimit;
            Incomplete = true;
            return;
        }
        Chars += add;
        if (string.IsNullOrEmpty(line)) return;
        char c0 = line[0];
        if (c0 == '[' || (c0 >= '0' && c0 <= '9') || (_inLegacyEvent && (c0 == ' ' || c0 == '\t'))) {
            Observe(line.Length > 768 ? line.Substring(0, 768) : line);
        }
    }

    public void Finish(long anchorWallTicks) {
        _inLegacyEvent = false;
        _legacyWin = null;
        _legacyRun = null;
        if (Windows.Count > 0 && _uptimeRuns.Count > 0) {
            Incomplete = true;
        } else if (Windows.Count == 0 && _uptimeRuns.Count > 0) {
            if (anchorWallTicks > 0) {
                UptimeRun last = _uptimeRuns[_uptimeRuns.Count - 1];
                long spanTicks = (long)((last.LastUptimeMs - last.FirstUptimeMs) * TimeSpan.TicksPerMillisecond);
                long firstTicks = anchorWallTicks - spanTicks;
                if (firstTicks > 0) {
                    long bootTicks = firstTicks - (long)(last.FirstUptimeMs * TimeSpan.TicksPerMillisecond);
                    Windows.Add(new HeapGcClockWindow {
                        First = firstTicks,
                        Last = anchorWallTicks,
                        Utc = false,
                        AnchoredFromZip = true,
                        LocalOffset = null,
                        Boot = bootTicks > 0 ? (long?)bootTicks : null,
                        GcCount = last.GcCount,
                        FullGcCount = last.FullGcCount,
                        EvacFailCount = last.EvacFailCount,
                        FirstHeapAfterMb = last.FirstHeapAfterMb,
                        LastHeapAfterMb = last.LastHeapAfterMb,
                        MinHeapAfterMb = last.MinHeapAfterMb,
                        MaxHeapAfterMb = last.MaxHeapAfterMb,
                        HeapCapacityMb = last.HeapCapacityMb
                    });
                    if (_uptimeRuns.Count > 1) Incomplete = true;
                } else {
                    SawUnsupportedTimestamp = true;
                }
            } else {
                SawUnsupportedTimestamp = true;
            }
        }
    }

    public static HeapGcClockEvidence Read(Stream stream, long charLimit) {
        return Read(stream, charLimit, 0L);
    }

    public static HeapGcClockEvidence Read(Stream stream, long charLimit, long anchorWallTicks) {
        var res = new HeapGcClockEvidence(charLimit);
        // Bound decompressed input and retained line prefix even on malformed/compressed files.
        using (var reader = new StreamReader(stream, new UTF8Encoding(false, false), true, 16384, true)) {
            var buffer = new char[16384];
            var line = new StringBuilder(512);
            while (!res.Incomplete) {
                if (res.Chars >= charLimit) {
                    res.Incomplete = reader.Peek() >= 0;
                    break;
                }
                int n = reader.Read(buffer, 0, (int)Math.Min(buffer.Length, charLimit - res.Chars));
                if (n == 0) break;
                res.Chars += n;
                int pos = 0;
                while (pos < n && !res.Incomplete) {
                    int newline = Array.IndexOf(buffer, '\n', pos, n - pos);
                    int end = newline < 0 ? n : newline;
                    int keep = Math.Min(end - pos, 768 - line.Length);
                    if (keep > 0) line.Append(buffer, pos, keep);
                    if (newline >= 0) {
                        if (line.Length > 0) {
                            char c0 = line[0];
                            if (c0 == '[' || (c0 >= '0' && c0 <= '9') || (res._inLegacyEvent && (c0 == ' ' || c0 == '\t'))) {
                                res.Observe(line.ToString());
                            }
                        }
                        line.Length = 0;
                    }
                    pos = newline < 0 ? n : newline + 1;
                }
            }
            if (!res.Incomplete && line.Length > 0) {
                char c0 = line[0];
                if (c0 == '[' || (c0 >= '0' && c0 <= '9') || (res._inLegacyEvent && (c0 == ' ' || c0 == '\t'))) {
                    res.Observe(line.ToString());
                }
            }
        }
        res.Finish(anchorWallTicks);
        return res;
    }
}
}
