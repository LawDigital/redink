// P18 W415 Lesedienst: path jail.
// Every file operation of the Lesedienst goes through this class. A path is always given as
// (root id, relative path). The relative path is checked syntactically, every existing component
// is checked for links/reparse points, and the final handle is verified with the operating system
// (Windows: GetFinalPathNameByHandle; macOS: component-wise openat with O_NOFOLLOW).
// Nothing outside the granted folder (and its subfolders) can be reached: no "..", no absolute
// paths, no UNC/device paths, no alternate data streams, no 8.3 short names, no symlinks,
// junctions or other reparse points.
using System.Runtime.InteropServices;
using System.Text;
using Microsoft.Win32.SafeHandles;

namespace RedInk.Lesedienst;

public sealed class JailException : Exception
{
    public string Code { get; }
    public JailException(string code, string message) : base(message) { Code = code; }
}

/// <summary>A folder the user released in the native folder dialog.</summary>
public sealed record GrantedRoot(string Id, string Label, string LocalPath, bool Writable);

public sealed class PathJail
{
    public const int MaxRelativeLength = 1024;
    public const int MaxComponentLength = 255;
    public const int MaxDepth = 64;

    static readonly HashSet<string> WindowsReserved = new(StringComparer.OrdinalIgnoreCase)
    {
        "CON","PRN","AUX","NUL","CONIN$","CONOUT$","CLOCK$",
        "COM0","COM1","COM2","COM3","COM4","COM5","COM6","COM7","COM8","COM9","COM¹","COM²","COM³",
        "LPT0","LPT1","LPT2","LPT3","LPT4","LPT5","LPT6","LPT7","LPT8","LPT9","LPT¹","LPT²","LPT³",
    };

    readonly INativeFs fs;
    public GrantedRoot Root { get; }
    /// <summary>Final (canonical) path of the root, as reported by the operating system.</summary>
    public string RootFinal { get; }

    public PathJail(GrantedRoot root) : this(root, NativeFs.Current) { }

    internal PathJail(GrantedRoot root, INativeFs fs)
    {
        this.fs = fs;
        Root = root;
        if (string.IsNullOrWhiteSpace(root.LocalPath) || !Path.IsPathFullyQualified(root.LocalPath))
            throw new JailException("ROOT_INVALID", "The released folder path is not absolute.");
        if (!Directory.Exists(root.LocalPath))
            throw new JailException("ROOT_MISSING", "The released folder does not exist (any more).");
        RootFinal = TrimSep(fs.FinalPathOfDirectory(root.LocalPath));
    }

    static string TrimSep(string p) => p.Length > 3 ? p.TrimEnd('\\', '/') : p;

    /// <summary>Syntactic check of a relative path; returns its components (empty array = the root).</summary>
    public static string[] SplitRelative(string? relative, bool windows)
    {
        relative ??= "";
        if (relative.Length > MaxRelativeLength) throw new JailException("PATH_TOO_LONG", "The path is too long.");
        if (relative.IndexOf('\0') >= 0) throw new JailException("PATH_INVALID", "The path contains a NUL character.");
        var norm = relative.Replace('\\', '/');
        if (norm.StartsWith('/') || norm == "~" || norm.StartsWith("~/"))
            throw new JailException("PATH_ABSOLUTE", "Only paths inside the released folder are allowed.");
        if (norm.Length >= 2 && norm[1] == ':')
            throw new JailException("PATH_ABSOLUTE", "Drive paths are not allowed.");
        var parts = norm.Split('/', StringSplitOptions.None);
        var result = new List<string>();
        foreach (var raw in parts)
        {
            if (raw.Length == 0 || raw == ".")
            {
                if (raw.Length == 0 && result.Count == 0 && parts.Length == 1) continue; // "" = root
                if (raw == ".") continue;
                continue; // collapse "a//b" -> a/b (empty segment, harmless)
            }
            if (raw == "..") throw new JailException("PATH_TRAVERSAL", "\"..\" is not allowed.");
            if (raw.Length > MaxComponentLength) throw new JailException("PATH_TOO_LONG", "A name is too long.");
            foreach (var ch in raw)
                if (ch < 32) throw new JailException("PATH_INVALID", "The path contains control characters.");
            if (windows)
            {
                if (raw.IndexOfAny(new[] { '<', '>', ':', '"', '|', '?', '*' }) >= 0)
                    throw new JailException("PATH_INVALID", "The name contains a character that is not allowed (also no alternate data streams).");
                if (raw.EndsWith('.') || raw.EndsWith(' '))
                    throw new JailException("PATH_INVALID", "Names must not end with a dot or a space.");
                var stem = raw.Split('.')[0].TrimEnd(' ');
                if (WindowsReserved.Contains(stem))
                    throw new JailException("PATH_DEVICE", "Device names are not allowed.");
            }
            else if (raw.IndexOf(':') >= 0 && OperatingSystem.IsMacOS())
            {
                // ':' is the legacy HFS separator; Finder shows it as '/'. Refuse to avoid confusion.
                throw new JailException("PATH_INVALID", "The name contains ':'.");
            }
            result.Add(raw);
        }
        if (result.Count > MaxDepth) throw new JailException("PATH_TOO_DEEP", "The folder depth is too large.");
        return result.ToArray();
    }

    /// <summary>
    /// Resolves (root, relative) to a full local path. Every existing component is checked: links,
    /// junctions and other reparse points are refused. 8.3 short names are refused (the long name
    /// found on disk must match exactly). Does not create anything.
    /// </summary>
    public string Resolve(string? relative)
    {
        var comps = SplitRelative(relative, OperatingSystem.IsWindows());
        var current = RootFinal;
        var missing = false;
        foreach (var c in comps)
        {
            var next = Path.Combine(current, c);
            if (!missing)
            {
                var info = fs.Inspect(next);
                if (info.Exists)
                {
                    if (info.IsLink) throw new JailException("PATH_LINK", "Links, shortcuts to folders and junctions are not followed.");
                    if (!string.Equals(info.NameOnDisk, c, StringComparison.Ordinal) &&
                        !string.Equals(info.NameOnDisk, c, StringComparison.OrdinalIgnoreCase))
                        throw new JailException("PATH_SHORT_NAME", "Short (8.3) names are not allowed; use the full name.");
                }
                else missing = true;
            }
            current = next;
        }
        if (!IsInside(current)) throw new JailException("PATH_OUTSIDE", "The path is outside the released folder.");
        return current;
    }

    public bool IsInside(string fullPath)
    {
        var cmp = StringComparison.Ordinal;
        if (string.Equals(fullPath, RootFinal, cmp)) return true;
        var prefix = RootFinal.EndsWith(Path.DirectorySeparatorChar) ? RootFinal : RootFinal + Path.DirectorySeparatorChar;
        return fullPath.StartsWith(prefix, cmp);
    }

    /// <summary>Checks with the OS that an opened handle really lies inside the root.</summary>
    public void VerifyHandle(SafeFileHandle handle)
    {
        var final = TrimSep(fs.FinalPathOf(handle));
        if (!IsInside(final))
            throw new JailException("PATH_OUTSIDE", "The opened object lies outside the released folder.");
    }

    public string RelativeOf(string fullPath)
    {
        if (!IsInside(fullPath)) throw new JailException("PATH_OUTSIDE", "Outside the released folder.");
        if (fullPath.Length <= RootFinal.Length) return "";
        return fullPath.Substring(RootFinal.Length).TrimStart('\\', '/').Replace('\\', '/');
    }

    // ---- verified open helpers -------------------------------------------------------------

    public FileStream OpenRead(string relative)
    {
        var full = Resolve(relative);
        var h = fs.Open(full, NativeOpen.ReadExisting);
        try
        {
            VerifyHandle(h);
            return new FileStream(h, FileAccess.Read, 81920);
        }
        catch { h.Dispose(); throw; }
    }

    public FileStream OpenWrite(string relative, bool createNew, bool overwrite, bool append)
    {
        RequireWritable();
        var full = Resolve(relative);
        var parent = Path.GetDirectoryName(full) ?? throw new JailException("PATH_INVALID", "No parent folder.");
        if (!IsInside(parent)) throw new JailException("PATH_OUTSIDE", "Outside the released folder.");
        if (!Directory.Exists(parent)) throw new JailException("PARENT_MISSING", "The target folder does not exist.");
        // P18 W443 (BUG-5060): the folders from the root down to the parent stay held (no rename, no replacement by
        // a junction) until the opened object is verified; an existing file is opened WITHOUT truncation and only
        // emptied after the check, on the same handle.
        using var hold = HoldParents(full);
        var exists = fs.Inspect(full);
        NativeOpen mode;
        bool truncate = false;
        if (exists.Exists)
        {
            if (exists.IsDirectory) throw new JailException("IS_DIRECTORY", "The target is a folder.");
            if (createNew || (!overwrite && !append)) throw new JailException("TARGET_EXISTS", "The file already exists.");
            mode = append ? NativeOpen.AppendExisting : NativeOpen.WriteExisting;
            truncate = !append;
        }
        else mode = NativeOpen.CreateNew;
        var h = fs.Open(full, mode);
        try
        {
            try { VerifyHandle(h); }
            catch (JailException) when (mode == NativeOpen.CreateNew)
            {
                fs.DeleteByHandle(h); // a file just created in the wrong place is removed again
                throw;
            }
            var stream = new FileStream(h, FileAccess.Write, 81920);
            if (truncate) stream.SetLength(0);
            if (mode == NativeOpen.AppendExisting) stream.Seek(0, SeekOrigin.End);
            return stream;
        }
        catch { h.Dispose(); throw; }
    }

    /// <summary>Opens a temporary write file for the final check and rename: verified inside the root; on Windows
    /// others may only read it while it is open (no writing, renaming or deleting).</summary>
    public SafeFileHandle OpenForCommit(string relative)
    {
        RequireWritable();
        var full = Resolve(relative);
        var h = fs.OpenForCommit(full);
        try { VerifyHandle(h); return h; }
        catch { h.Dispose(); throw; }
    }

    /// <summary>Opens an existing file for check-then-write on one handle: verified inside the root, no other program may
    /// read, write or delete it meanwhile (Windows sharing rules; macOS: exclusive advisory lock). Not emptied.</summary>
    public FileStream OpenWriteHeld(string relative)
    {
        RequireWritable();
        var full = Resolve(relative);
        var parent = Path.GetDirectoryName(full) ?? throw new JailException("PATH_INVALID", "No parent folder.");
        if (!Directory.Exists(parent)) throw new JailException("PARENT_MISSING", "The target folder does not exist.");
        using var hold = HoldParents(full);
        var h = fs.OpenExclusive(full);
        try { VerifyHandle(h); return new FileStream(h, FileAccess.ReadWrite, 81920); }
        catch { h.Dispose(); throw; }
    }

    /// <summary>Deletes the file behind a handle of <see cref="OpenForCommit"/> (never by its path).</summary>
    public void DeleteHeld(SafeFileHandle handle) { VerifyHandle(handle); fs.DeleteByHandle(handle); }

    /// <summary>Gives the object behind <paramref name="handle"/> the target name in the same folder (Windows: by
    /// handle; macOS: relative to the checked folder descriptor, then verified to be the same object).</summary>
    public void RenameTo(SafeFileHandle handle, string sourceFull, string targetFull, bool replace)
    {
        if (!IsInside(targetFull)) throw new JailException("PATH_OUTSIDE", "Outside the released folder.");
        fs.RenameByHandle(handle, sourceFull, targetFull, replace);
    }

    /// <summary>
    /// P18 W443 (BUG-5060): holds the released folder and every existing folder below it down to the parent of
    /// <paramref name="fullPath"/> open (Windows: without FILE_SHARE_DELETE), each verified to lie inside the root
    /// and to be no link. While held, none of them can be renamed, deleted or replaced, so a path checked before
    /// keeps pointing to the same objects for the following operation. Dispose releases them.
    /// </summary>
    public IDisposable HoldParents(string fullPath)
    {
        if (!IsInside(fullPath)) throw new JailException("PATH_OUTSIDE", "The path is outside the released folder.");
        var held = new List<SafeFileHandle>();
        try
        {
            var current = RootFinal;
            held.Add(Hold(current));
            var rel = fullPath.Length > RootFinal.Length ? fullPath.Substring(RootFinal.Length).TrimStart('\\', '/') : "";
            var comps = rel.Length == 0 ? Array.Empty<string>() : rel.Split(new[] { '\\', '/' }, StringSplitOptions.RemoveEmptyEntries);
            for (int i = 0; i < comps.Length - 1; i++)
            {
                current = Path.Combine(current, comps[i]);
                if (!Directory.Exists(current)) break; // folders still to be created are held by their own step
                held.Add(Hold(current));
            }
            return new HandleSet(held);
        }
        catch
        {
            foreach (var h in held) h.Dispose();
            throw;
        }
    }

    SafeFileHandle Hold(string dir)
    {
        var h = fs.OpenDirectoryHold(dir);
        try { VerifyHandle(h); return h; }
        catch { h.Dispose(); throw; }
    }

    sealed class HandleSet : IDisposable
    {
        readonly List<SafeFileHandle> handles;
        public HandleSet(List<SafeFileHandle> handles) { this.handles = handles; }
        public void Dispose() { for (int i = handles.Count - 1; i >= 0; i--) handles[i].Dispose(); handles.Clear(); }
    }

    public void VerifyDirectory(string fullPath)
    {
        using var h = fs.Open(fullPath, NativeOpen.Directory);
        VerifyHandle(h);
    }

    public void RequireWritable()
    {
        if (!Root.Writable) throw new JailException("ROOT_READ_ONLY", "This folder was released for reading only.");
    }
}

// ---- native layer ---------------------------------------------------------------------------

public enum NativeOpen { ReadExisting, Directory, CreateNew, TruncateExisting, AppendExisting, WriteExisting }

public readonly record struct FsInfo(bool Exists, bool IsDirectory, bool IsLink, string NameOnDisk);

internal interface INativeFs
{
    string FinalPathOfDirectory(string path);
    string FinalPathOf(SafeFileHandle handle);
    SafeFileHandle Open(string fullPath, NativeOpen mode);
    FsInfo Inspect(string fullPath);
    /// <summary>A folder handle that keeps the folder from being renamed, deleted or replaced while open.</summary>
    SafeFileHandle OpenDirectoryHold(string fullPath);
    /// <summary>Deletes the object behind an open handle (not by path).</summary>
    void DeleteByHandle(SafeFileHandle handle);
    /// <summary>Opens a file for check-then-rename (Windows: read + delete access, others may only read).</summary>
    SafeFileHandle OpenForCommit(string fullPath);
    /// <summary>Opens an existing file to read and write it while nobody else may (macOS: advisory lock).</summary>
    SafeFileHandle OpenExclusive(string fullPath);
    /// <summary>Renames the object behind the handle to targetFull (same folder).</summary>
    void RenameByHandle(SafeFileHandle handle, string sourceFull, string targetFull, bool replace);
}

internal static class NativeFs
{
    public static readonly INativeFs Current =
        OperatingSystem.IsWindows() ? new WindowsFs() :
        OperatingSystem.IsMacOS() ? new MacFs() :
        throw new PlatformNotSupportedException("The Lesedienst runs on Windows and macOS.");
}

internal sealed class WindowsFs : INativeFs
{
    const uint GENERIC_READ = 0x80000000, GENERIC_WRITE = 0x40000000, FILE_READ_ATTRIBUTES = 0x80, FILE_APPEND_DATA = 0x4, SYNCHRONIZE = 0x100000;
    const uint DELETE = 0x10000, FILE_LIST_DIRECTORY = 0x1; // a real access right: only then sharing modes apply
    const uint SHARE_ALL = 0x7, SHARE_READ_WRITE = 0x3;
    const uint CREATE_NEW = 1, OPEN_EXISTING = 3, TRUNCATE_EXISTING = 5;
    const uint FLAG_OPEN_REPARSE_POINT = 0x00200000, FLAG_BACKUP_SEMANTICS = 0x02000000;
    const uint ATTR_REPARSE = 0x400, ATTR_DIRECTORY = 0x10;

    [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
    static extern SafeFileHandle CreateFileW(string name, uint access, uint share, IntPtr sec, uint disposition, uint flags, IntPtr template);

    [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
    static extern uint GetFinalPathNameByHandleW(SafeFileHandle h, StringBuilder buf, uint len, uint flags);

    [StructLayout(LayoutKind.Sequential)]
    struct BY_HANDLE_FILE_INFORMATION
    {
        public uint FileAttributes; public long CreationTime, LastAccessTime, LastWriteTime;
        public uint VolumeSerialNumber, FileSizeHigh, FileSizeLow, NumberOfLinks, FileIndexHigh, FileIndexLow;
    }

    [DllImport("kernel32.dll", SetLastError = true)]
    static extern bool GetFileInformationByHandle(SafeFileHandle h, out BY_HANDLE_FILE_INFORMATION info);

    static string Long(string p) => p.StartsWith(@"\\?\", StringComparison.Ordinal) ? p :
        p.StartsWith(@"\\", StringComparison.Ordinal) ? @"\\?\UNC\" + p.Substring(2) : @"\\?\" + p;

    public string FinalPathOfDirectory(string path)
    {
        using var h = Open(Path.GetFullPath(path), NativeOpen.Directory, followRoot: true);
        return FinalPathOf(h);
    }

    public string FinalPathOf(SafeFileHandle handle)
    {
        var sb = new StringBuilder(1024);
        var n = GetFinalPathNameByHandleW(handle, sb, (uint)sb.Capacity, 0);
        if (n == 0) throw new JailException("PATH_UNVERIFIABLE", "The path could not be verified.");
        if (n > sb.Capacity) { sb = new StringBuilder((int)n + 1); n = GetFinalPathNameByHandleW(handle, sb, (uint)sb.Capacity, 0); }
        var s = sb.ToString();
        if (s.StartsWith(@"\\?\UNC\", StringComparison.Ordinal)) return @"\\" + s.Substring(8);
        if (s.StartsWith(@"\\?\", StringComparison.Ordinal)) return s.Substring(4);
        return s;
    }

    public SafeFileHandle Open(string fullPath, NativeOpen mode) => Open(fullPath, mode, followRoot: false);

    public SafeFileHandle OpenExclusive(string fullPath) => Open(fullPath, NativeOpen.WriteExisting, followRoot: false, share: 0);

    SafeFileHandle Open(string fullPath, NativeOpen mode, bool followRoot, uint share = SHARE_ALL)
    {
        uint access, disp, flags = followRoot ? FLAG_BACKUP_SEMANTICS : FLAG_BACKUP_SEMANTICS | FLAG_OPEN_REPARSE_POINT;
        switch (mode)
        {
            case NativeOpen.ReadExisting: access = GENERIC_READ; disp = OPEN_EXISTING; break;
            case NativeOpen.Directory: access = FILE_READ_ATTRIBUTES | SYNCHRONIZE; disp = OPEN_EXISTING; break;
            case NativeOpen.CreateNew: access = GENERIC_WRITE | GENERIC_READ | DELETE; disp = CREATE_NEW; break;
            case NativeOpen.WriteExisting: access = GENERIC_WRITE | GENERIC_READ; disp = OPEN_EXISTING; break;
            case NativeOpen.TruncateExisting: access = GENERIC_WRITE | GENERIC_READ; disp = TRUNCATE_EXISTING; break;
            default: access = GENERIC_WRITE | GENERIC_READ; disp = OPEN_EXISTING; break;
        }
        var h = CreateFileW(Long(fullPath), access, share, IntPtr.Zero, disp, flags, IntPtr.Zero);
        if (h.IsInvalid)
        {
            var err = Marshal.GetLastWin32Error();
            h.Dispose();
            throw err switch
            {
                2 or 3 => new JailException("NOT_FOUND", "The file or folder does not exist."),
                5 => new JailException("ACCESS_DENIED", "Windows denied access."),
                32 or 33 => new JailException("FILE_IN_USE", "The file is in use by another program."),
                80 or 183 => new JailException("TARGET_EXISTS", "The file already exists."),
                _ => new JailException("IO_ERROR", $"Windows error {err}."),
            };
        }
        if (!followRoot && GetFileInformationByHandle(h, out var info))
        {
            if ((info.FileAttributes & ATTR_REPARSE) != 0)
            {
                h.Dispose();
                throw new JailException("PATH_LINK", "Links and junctions are not followed.");
            }
            var isDir = (info.FileAttributes & ATTR_DIRECTORY) != 0;
            if (mode == NativeOpen.Directory && !isDir) { h.Dispose(); throw new JailException("NOT_A_DIRECTORY", "Not a folder."); }
            if (mode != NativeOpen.Directory && isDir) { h.Dispose(); throw new JailException("IS_DIRECTORY", "The target is a folder."); }
        }
        return h;
    }

    [StructLayout(LayoutKind.Sequential)]
    struct FILE_DISPOSITION_INFO { public byte DeleteFile; }

    [DllImport("kernel32.dll", SetLastError = true)]
    static extern bool SetFileInformationByHandle(SafeFileHandle h, int infoClass, ref FILE_DISPOSITION_INFO info, uint size);

    public SafeFileHandle OpenDirectoryHold(string fullPath)
    {
        // No FILE_SHARE_DELETE (and a data access right, without which Windows does not enforce sharing):
        // while this handle is open nobody can rename, delete or replace the folder.
        var h = CreateFileW(Long(fullPath), FILE_LIST_DIRECTORY | FILE_READ_ATTRIBUTES | SYNCHRONIZE, SHARE_READ_WRITE, IntPtr.Zero, OPEN_EXISTING,
            FLAG_BACKUP_SEMANTICS | FLAG_OPEN_REPARSE_POINT, IntPtr.Zero);
        if (h.IsInvalid)
        {
            var err = Marshal.GetLastWin32Error();
            h.Dispose();
            throw err switch
            {
                2 or 3 => new JailException("NOT_FOUND", "The file or folder does not exist."),
                5 => new JailException("ACCESS_DENIED", "Windows denied access."),
                32 or 33 => new JailException("FILE_IN_USE", "The folder is in use by another program."),
                _ => new JailException("IO_ERROR", $"Windows error {err}."),
            };
        }
        if (!GetFileInformationByHandle(h, out var info) || (info.FileAttributes & ATTR_REPARSE) != 0 || (info.FileAttributes & ATTR_DIRECTORY) == 0)
        {
            h.Dispose();
            throw new JailException("PATH_LINK", "Links and junctions are not followed.");
        }
        return h;
    }

    public void DeleteByHandle(SafeFileHandle handle)
    {
        var info = new FILE_DISPOSITION_INFO { DeleteFile = 1 };
        SetFileInformationByHandle(handle, 4 /* FileDispositionInfo */, ref info, 1);
    }

    const uint SHARE_READ = 0x1;

    [DllImport("kernel32.dll", SetLastError = true)]
    static extern bool SetFileInformationByHandle(SafeFileHandle h, int infoClass, IntPtr info, uint size);

    public SafeFileHandle OpenForCommit(string fullPath)
    {
        var h = CreateFileW(Long(fullPath), GENERIC_READ | DELETE, SHARE_READ, IntPtr.Zero, OPEN_EXISTING,
            FLAG_BACKUP_SEMANTICS | FLAG_OPEN_REPARSE_POINT, IntPtr.Zero);
        if (h.IsInvalid)
        {
            var err = Marshal.GetLastWin32Error();
            h.Dispose();
            throw err switch
            {
                2 or 3 => new JailException("NOT_FOUND", "The file or folder does not exist."),
                5 => new JailException("ACCESS_DENIED", "Windows denied access."),
                32 or 33 => new JailException("FILE_IN_USE", "The file is in use by another program."),
                _ => new JailException("IO_ERROR", $"Windows error {err}."),
            };
        }
        if (!GetFileInformationByHandle(h, out var info) || (info.FileAttributes & ATTR_REPARSE) != 0 || (info.FileAttributes & ATTR_DIRECTORY) != 0)
        {
            h.Dispose();
            throw new JailException("PATH_LINK", "Links, junctions and folders cannot be committed.");
        }
        return h;
    }

    public void RenameByHandle(SafeFileHandle handle, string sourceFull, string targetFull, bool replace)
    {
        // FILE_RENAME_INFO: ReplaceIfExists (4 bytes), RootDirectory (pointer, aligned), FileNameLength (4), FileName.
        var name = System.Text.Encoding.Unicode.GetBytes(Long(targetFull));
        int rootAt = IntPtr.Size == 8 ? 8 : 4, lenAt = rootAt + IntPtr.Size, nameAt = lenAt + 4;
        int size = nameAt + name.Length + 2;
        var buf = Marshal.AllocHGlobal(size);
        try
        {
            Marshal.Copy(new byte[size], 0, buf, size);
            Marshal.WriteInt32(buf, 0, replace ? 1 : 0);
            Marshal.WriteIntPtr(buf, rootAt, IntPtr.Zero);
            Marshal.WriteInt32(buf, lenAt, name.Length);
            Marshal.Copy(name, 0, buf + nameAt, name.Length);
            if (!SetFileInformationByHandle(handle, 3 /* FileRenameInfo */, buf, (uint)size))
            {
                var err = Marshal.GetLastWin32Error();
                throw err switch
                {
                    80 or 183 => new JailException("TARGET_EXISTS", "The target already exists."),
                    5 => new JailException("ACCESS_DENIED", "Windows denied access (is the target open in another program?)."),
                    32 or 33 => new JailException("FILE_IN_USE", "The file is in use by another program."),
                    _ => new JailException("IO_ERROR", $"Windows error {err}."),
                };
            }
        }
        finally { Marshal.FreeHGlobal(buf); }
    }

    public FsInfo Inspect(string fullPath)
    {
        try
        {
            var fi = new FileInfo(fullPath);
            var attrs = File.GetAttributes(fullPath);
            var parent = Path.GetDirectoryName(fullPath)!;
            // The name exactly as stored on disk (detects 8.3 short names and case mismatches).
            var onDisk = new DirectoryInfo(parent).EnumerateFileSystemInfos(Path.GetFileName(fullPath)).FirstOrDefault()?.Name ?? "";
            return new FsInfo(true, attrs.HasFlag(FileAttributes.Directory), attrs.HasFlag(FileAttributes.ReparsePoint), onDisk);
        }
        catch (FileNotFoundException) { return new FsInfo(false, false, false, ""); }
        catch (DirectoryNotFoundException) { return new FsInfo(false, false, false, ""); }
    }
}

internal sealed unsafe class MacFs : INativeFs
{
    // macOS (Darwin) constants.
    const int O_RDONLY = 0x0, O_WRONLY = 0x1, O_RDWR = 0x2, O_APPEND = 0x8, O_CREAT = 0x200, O_TRUNC = 0x400, O_EXCL = 0x800;
    const int O_NOFOLLOW = 0x100, O_DIRECTORY = 0x100000, O_CLOEXEC = 0x1000000;
    const int AT_FDCWD = -2;
    const int F_GETPATH = 50;

    // openat and fcntl are variadic. On Apple arm64 variadic arguments are passed on the stack;
    // the dummy register arguments make the real variadic argument land on the stack (9th slot).
    [DllImport("libc", SetLastError = true)]
    static extern int openat(int dirfd, byte* path, int flags, long r3, long r4, long r5, long r6, long r7, int mode);
    [DllImport("libc", SetLastError = true)]
    static extern int fcntl(int fd, int cmd, long r2, long r3, long r4, long r5, long r6, long r7, byte* buf);
    [DllImport("libc", SetLastError = true)]
    static extern int close(int fd);

    static int OpenAt(int dirfd, string name, int flags, int mode)
    {
        var bytes = Encoding.UTF8.GetBytes(name + "\0");
        fixed (byte* p = bytes) return openat(dirfd, p, flags, 0, 0, 0, 0, 0, mode);
    }

    public string FinalPathOfDirectory(string path)
    {
        var fd = OpenAt(AT_FDCWD, Path.GetFullPath(path), O_RDONLY | O_DIRECTORY | O_CLOEXEC, 0);
        if (fd < 0) throw new JailException("ROOT_MISSING", "The released folder cannot be opened.");
        using var h = new SafeFileHandle((IntPtr)fd, true);
        return FinalPathOf(h);
    }

    public string FinalPathOf(SafeFileHandle handle)
    {
        var buf = new byte[1024];
        fixed (byte* b = buf)
        {
            if (fcntl((int)handle.DangerousGetHandle(), F_GETPATH, 0, 0, 0, 0, 0, 0, b) < 0)
                throw new JailException("PATH_UNVERIFIABLE", "The path could not be verified.");
        }
        var len = Array.IndexOf(buf, (byte)0);
        return Encoding.UTF8.GetString(buf, 0, len < 0 ? buf.Length : len);
    }

    public SafeFileHandle Open(string fullPath, NativeOpen mode)
    {
        // Walk component by component with O_NOFOLLOW so no link can be traversed anywhere.
        var parts = fullPath.Split('/', StringSplitOptions.RemoveEmptyEntries);
        var dir = OpenAt(AT_FDCWD, "/", O_RDONLY | O_DIRECTORY | O_CLOEXEC, 0);
        if (dir < 0) throw new JailException("IO_ERROR", "Cannot open /.");
        try
        {
            for (int i = 0; i < parts.Length - 1; i++)
            {
                var next = OpenAt(dir, parts[i], O_RDONLY | O_DIRECTORY | O_NOFOLLOW | O_CLOEXEC, 0);
                if (next < 0) throw Map(Marshal.GetLastWin32Error());
                close(dir); dir = next;
            }
            var last = parts.Length == 0 ? "." : parts[^1];
            int flags = mode switch
            {
                NativeOpen.ReadExisting => O_RDONLY,
                NativeOpen.Directory => O_RDONLY | O_DIRECTORY,
                NativeOpen.CreateNew => O_RDWR | O_CREAT | O_EXCL,
                NativeOpen.TruncateExisting => O_RDWR | O_TRUNC,
                NativeOpen.WriteExisting => O_RDWR,
                _ => O_RDWR | O_APPEND,
            };
            var fd = OpenAt(dir, last, flags | O_NOFOLLOW | O_CLOEXEC, 0x1A4 /* 0644 */);
            if (fd < 0) throw Map(Marshal.GetLastWin32Error());
            var h = new SafeFileHandle((IntPtr)fd, true);
            if (mode != NativeOpen.Directory && Directory.Exists(fullPath) && !File.Exists(fullPath))
            { h.Dispose(); throw new JailException("IS_DIRECTORY", "The target is a folder."); }
            return h;
        }
        finally { if (dir >= 0) close(dir); }
    }

    // macOS: the component-wise O_NOFOLLOW walk already binds an open to the objects it passed; a held folder
    // descriptor keeps the folder object itself (path-based follow-up operations stay as before).
    public SafeFileHandle OpenDirectoryHold(string fullPath) => Open(fullPath, NativeOpen.Directory);

    public void DeleteByHandle(SafeFileHandle handle)
    {
        try { var p = FinalPathOf(handle); if (File.Exists(p)) File.Delete(p); } catch { }
    }

    [DllImport("libc", SetLastError = true)]
    static extern int renameatx_np(int fromfd, byte* from, int tofd, byte* to, uint flags);
    const uint RENAME_EXCL = 0x4;

    [DllImport("libc", SetLastError = true)]
    static extern int flock(SafeFileHandle fd, int operation);

    // P18 W744 (Mac 2.2.7): macOS has no Windows sharing modes. While a temporary file is committed, the commit
    // holds an exclusive advisory lock (flock). Programs that also lock - .NET FileStream does for every open
    // file on macOS, FileShare.None as LOCK_EX, otherwise LOCK_SH - make the commit refuse with FILE_IN_USE.
    // Programs that never lock are not seen (advisory locks only); the size and SHA-256 checks still apply.
    public SafeFileHandle OpenForCommit(string fullPath) => OpenLocked(fullPath, NativeOpen.ReadExisting);

    public SafeFileHandle OpenExclusive(string fullPath) => OpenLocked(fullPath, NativeOpen.WriteExisting);

    SafeFileHandle OpenLocked(string fullPath, NativeOpen mode)
    {
        const int LOCK_EX = 2, LOCK_NB = 4, EINTR = 4, EWOULDBLOCK = 35;
        var handle = Open(fullPath, mode);
        while (flock(handle, LOCK_EX | LOCK_NB) != 0)
        {
            int error = Marshal.GetLastWin32Error();
            if (error == EINTR) continue;
            handle.Dispose();
            if (error == EWOULDBLOCK)
                throw new JailException("FILE_IN_USE", "The file is in use by another program.");
            throw Map(error);
        }
        return handle;
    }

    public void RenameByHandle(SafeFileHandle handle, string sourceFull, string targetFull, bool replace)
    {
        // The rename runs relative to a descriptor of the checked folder (component-wise O_NOFOLLOW walk), never by
        // a path string that could point elsewhere meanwhile; afterwards the renamed object must be the checked one.
        var dirPath = Path.GetDirectoryName(sourceFull) ?? throw new JailException("PATH_INVALID", "No parent folder.");
        if (!string.Equals(dirPath, Path.GetDirectoryName(targetFull), StringComparison.Ordinal))
            throw new JailException("TEMP_FOLDER_MISMATCH", "The temporary file must be in the folder of the target.");
        using var dir = Open(dirPath, NativeOpen.Directory);
        var from = System.Text.Encoding.UTF8.GetBytes(Path.GetFileName(sourceFull) + "\0");
        var to = System.Text.Encoding.UTF8.GetBytes(Path.GetFileName(targetFull) + "\0");
        int fd = (int)dir.DangerousGetHandle();
        fixed (byte* f = from)
        fixed (byte* t = to)
        {
            if (renameatx_np(fd, f, fd, t, replace ? 0u : RENAME_EXCL) != 0)
                throw Map(Marshal.GetLastWin32Error());
        }
        if (!string.Equals(FinalPathOf(handle), targetFull, StringComparison.Ordinal))
            throw new JailException("COMMIT_CHANGED", "The file changed while it was saved; please try again.");
    }

    static JailException Map(int errno) => errno switch
    {
        2 => new JailException("NOT_FOUND", "The file or folder does not exist."),
        13 or 1 => new JailException("ACCESS_DENIED", "macOS denied access."),
        17 => new JailException("TARGET_EXISTS", "The file already exists."),
        20 => new JailException("NOT_A_DIRECTORY", "Not a folder."),
        21 => new JailException("IS_DIRECTORY", "The target is a folder."),
        62 => new JailException("PATH_LINK", "Links are not followed."), // ELOOP
        _ => new JailException("IO_ERROR", $"macOS error {errno}."),
    };

    public FsInfo Inspect(string fullPath)
    {
        try
        {
            var attrs = File.GetAttributes(fullPath);
            var fi = new FileInfo(fullPath);
            var isLink = fi.LinkTarget != null || attrs.HasFlag(FileAttributes.ReparsePoint);
            return new FsInfo(true, attrs.HasFlag(FileAttributes.Directory), isLink, Path.GetFileName(fullPath));
        }
        catch (FileNotFoundException) { return new FsInfo(false, false, false, ""); }
        catch (DirectoryNotFoundException) { return new FsInfo(false, false, false, ""); }
    }
}
