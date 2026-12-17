using System.Buffers.Binary;
using System.IO;
using System.Runtime.InteropServices;
using System.Text;
using Microsoft.Win32;

namespace BckPPT.PowerPoint;

/// <summary>
/// PowerPoint가 이 PC에서 그 글꼴로 그릴 수 있는지. 글꼴을 GDI로 잡아 실제로 잡힌 글꼴의 이름표(name 표)와 견준다 —
/// 없는 글꼴은 GDI가 굴림 등으로 바꿔 잡고, "Malgun Gothic"과 "맑은 고딕"처럼 이름이 둘인 글꼴도 이름표에는 다 있다.
/// Office가 내려받은 글꼴(CloudFonts)은 Windows에 설치되지 않아 그 폴더를 따로 본다.
/// </summary>
public static class FontAvailability
{
    private const uint NameTable = 0x656D616E; // 'name' (리틀 엔디언)
    private const uint GdiError = 0xFFFFFFFF;

    public static bool IsAvailable(string fontName)
    {
        var name = fontName.Trim().TrimStart('@');
        if (name.Length == 0) return true;
        var (face, names) = Realize(name);
        if (names.Contains(name)) return true;
        // 변형 글꼴은 이름표에 "Noto Sans KR"만 있어도 "Noto Sans KR Medium"으로 잡힌다. 레지스트리 대체(Helvetica→Arial)는 뺀다.
        if (string.Equals(face, name, StringComparison.OrdinalIgnoreCase) && !IsRegistrySubstitute(name)) return true;
        return CloudFontNames.Value.Contains(name);
    }

    private static bool IsRegistrySubstitute(string name)
    {
        using var key = Registry.LocalMachine.OpenSubKey(@"SOFTWARE\Microsoft\Windows NT\CurrentVersion\FontSubstitutes");
        return key?.GetValue(name) is not null;
    }

    private static (string Face, HashSet<string> Names) Realize(string name)
    {
        IntPtr dc = CreateCompatibleDC(IntPtr.Zero);
        IntPtr font = CreateFontW(-20, 0, 0, 0, 400, 0, 0, 0, 1 /* DEFAULT_CHARSET */, 0, 0, 0, 0, name.Length > 31 ? name[..31] : name);
        IntPtr old = SelectObject(dc, font);
        try
        {
            var face = new StringBuilder(64);
            GetTextFaceW(dc, face.Capacity, face);
            uint size = GetFontData(dc, NameTable, 0, null, 0);
            if (size is 0 or GdiError) return (face.ToString(), []);
            var table = new byte[size];
            return GetFontData(dc, NameTable, 0, table, size) == size ? (face.ToString(), ReadNames(table)) : (face.ToString(), []);
        }
        finally
        {
            SelectObject(dc, old);
            DeleteObject(font);
            DeleteDC(dc);
        }
    }

    /// <summary>name 표의 가족 이름(1)·전체 이름(4)·조판용 가족 이름(16). 망가진 표면 읽은 데까지만.</summary>
    public static HashSet<string> ReadNames(ReadOnlySpan<byte> table)
    {
        var names = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        if (table.Length < 6) return names;
        int count = BinaryPrimitives.ReadUInt16BigEndian(table[2..]), strings = BinaryPrimitives.ReadUInt16BigEndian(table[4..]);
        for (int i = 0; i < count && 6 + (i + 1) * 12 <= table.Length; i++)
        {
            var record = table.Slice(6 + i * 12, 12);
            int platform = BinaryPrimitives.ReadUInt16BigEndian(record), id = BinaryPrimitives.ReadUInt16BigEndian(record[6..]);
            int length = BinaryPrimitives.ReadUInt16BigEndian(record[8..]), offset = strings + BinaryPrimitives.ReadUInt16BigEndian(record[10..]);
            if (platform is not (0 or 3) || id is not (1 or 4 or 16) || offset + length > table.Length) continue;
            names.Add(Encoding.BigEndianUnicode.GetString(table.Slice(offset, length)).Trim('\0', ' '));
        }
        return names;
    }

    private static readonly Lazy<HashSet<string>> CloudFontNames = new(() =>
    {
        var names = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var root = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "Microsoft", "FontCache", "4", "CloudFonts");
        if (!Directory.Exists(root)) return names;
        foreach (var file in Directory.EnumerateFiles(root, "*", SearchOption.AllDirectories))
        {
            names.Add(Path.GetFileName(Path.GetDirectoryName(file)!));
            try { names.UnionWith(ReadFontFileNames(file)); } catch (Exception ex) when (ex is IOException or UnauthorizedAccessException) { }
        }
        return names;
    });

    private static HashSet<string> ReadFontFileNames(string path)
    {
        using var stream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete);
        Span<byte> head = stackalloc byte[12];
        if (stream.ReadAtLeast(head, 12, throwOnEndOfStream: false) < 12) return [];
        int tables = BinaryPrimitives.ReadUInt16BigEndian(head[4..]);
        Span<byte> entry = stackalloc byte[16];
        for (int i = 0; i < tables; i++)
        {
            if (stream.ReadAtLeast(entry, 16, throwOnEndOfStream: false) < 16) return [];
            if (!entry[..4].SequenceEqual("name"u8)) continue;
            long offset = BinaryPrimitives.ReadUInt32BigEndian(entry[8..]), length = BinaryPrimitives.ReadUInt32BigEndian(entry[12..]);
            if (offset + length > stream.Length) return [];
            var table = new byte[length];
            stream.Position = offset;
            stream.ReadExactly(table);
            return ReadNames(table);
        }
        return [];
    }

    [DllImport("gdi32.dll", CharSet = CharSet.Unicode)]
    private static extern IntPtr CreateFontW(int height, int width, int escapement, int orientation, int weight, uint italic, uint underline,
        uint strikeOut, uint charSet, uint outPrecision, uint clipPrecision, uint quality, uint pitchAndFamily, string face);
    [DllImport("gdi32.dll")] private static extern IntPtr CreateCompatibleDC(IntPtr dc);
    [DllImport("gdi32.dll")] private static extern IntPtr SelectObject(IntPtr dc, IntPtr handle);
    [DllImport("gdi32.dll")] private static extern bool DeleteObject(IntPtr handle);
    [DllImport("gdi32.dll")] private static extern bool DeleteDC(IntPtr dc);
    [DllImport("gdi32.dll", CharSet = CharSet.Unicode)] private static extern int GetTextFaceW(IntPtr dc, int count, StringBuilder face);
    [DllImport("gdi32.dll")] private static extern uint GetFontData(IntPtr dc, uint table, uint offset, byte[]? buffer, uint count);
}
