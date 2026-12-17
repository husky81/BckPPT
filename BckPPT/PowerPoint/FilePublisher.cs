using System.IO;

namespace BckPPT.PowerPoint;

/// <summary>여러 파일을 한 벌로 옮긴다. 하나라도 실패하면 전부 되돌려 만들다 만 파일도, 잃어버린 옛 파일도 없다.</summary>
public static class FilePublisher
{
    public static void Publish(IReadOnlyList<(string Source, string Target)> files, bool overwrite)
    {
        string mark = $".{Guid.NewGuid():N}";
        var staged = new List<string>();
        var placed = new List<string>();
        var backups = new List<(string Backup, string Target)>();
        var directories = new List<string>();
        try
        {
            foreach (var directory in files.Select(f => Path.GetDirectoryName(f.Target)!).Distinct(StringComparer.OrdinalIgnoreCase))
                CreateDirectory(directory, directories);
            // 다른 드라이브일 수 있으니 먼저 같은 폴더에 복사해 두고, 이름 바꾸기로 한꺼번에 자리를 잡는다.
            foreach (var (source, target) in files)
            {
                staged.Add(target + mark + ".new");
                File.Copy(source, staged[^1]);
            }
            for (int i = 0; i < files.Count; i++)
            {
                string target = files[i].Target;
                if (File.Exists(target))
                {
                    if (!overwrite) throw new IOException($"같은 이름의 파일이 이미 있습니다: {target}");
                    string backup = target + mark + ".old";
                    File.Move(target, backup);
                    backups.Add((backup, target));
                }
                File.Move(staged[i], target);
                placed.Add(target);
            }
        }
        catch
        {
            foreach (var path in placed.Concat(staged)) TryDelete(path);
            foreach (var (backup, target) in backups) { try { File.Move(backup, target, overwrite: true); } catch { } }
            for (int i = directories.Count - 1; i >= 0; i--) { try { Directory.Delete(directories[i]); } catch { } } // 비어 있을 때만 지워진다
            throw;
        }
        foreach (var (backup, _) in backups) TryDelete(backup);
    }

    private static void CreateDirectory(string path, List<string> created)
    {
        if (Directory.Exists(path)) return;
        if (Path.GetDirectoryName(path) is { Length: > 0 } parent) CreateDirectory(parent, created);
        Directory.CreateDirectory(path);
        created.Add(path);
    }

    private static void TryDelete(string path)
    {
        try { File.Delete(path); } catch (Exception ex) when (ex is IOException or UnauthorizedAccessException) { }
    }
}
