using System.Text;
using SharePoint.Lists.Scaffolding;

namespace SharePoint.Lists.Tool;

/// <summary>
/// Writes the generated files to the developer's folder, which holds the developer's own files too: a file without the
/// generated header is never replaced, and no file is ever deleted.
/// </summary>
internal static class OutputFolder
{
    /// <summary>The size of the buffer of a file that is written. With one, a full disk would be noticed only when the file is closed, and once more every time that is tried.</summary>
    private const int Unbuffered = 0;

    /// <summary>The C# files in the folder, whoever wrote them; none if there is no such folder.</summary>
    /// <param name="folder">The folder.</param>
    /// <exception cref="ScaffoldingException">One cannot be read, so it is not known which names it has.</exception>
    public static IReadOnlyList<ScaffoldedFile> Read(string folder)
    {
        if (!Directory.Exists(folder))
        {
            return [];
        }

        var files = new List<ScaffoldedFile>();
        foreach (var path in Directory.GetFiles(folder, "*.cs").Order(StringComparer.Ordinal))
        {
            try
            {
                using var reader = new StreamReader(OpenToRead(path));
                files.Add(new ScaffoldedFile(Path.GetFileName(path), reader.ReadToEnd()));
            }
            catch (FileNotFoundException)
            {
                // A link to nowhere: Emacs puts one beside a file that is being edited.
            }
            catch (Exception failure) when (failure is IOException or UnauthorizedAccessException)
            {
                throw new ScaffoldingException($"Nothing was written, since {Path.GetFullPath(path)} cannot be read: {failure.Message}", failure);
            }
        }

        return files;
    }

    /// <summary>
    /// Fails as <see cref="Write"/> would, as far as it can be told before there is anything to write: for whoever would have to sign in to
    /// find out.
    /// </summary>
    /// <param name="folder">The folder, which need not exist.</param>
    /// <param name="names">The names of files that will be written.</param>
    /// <param name="force">Whether files the tool generated before are replaced.</param>
    /// <exception cref="ScaffoldingException">The folder cannot be made, or a file may not be replaced.</exception>
    public static void Check(string folder, IEnumerable<string> names, bool force)
    {
        RefuseWhatIsNoFolder(Path.GetFullPath(folder));
        var targets = TargetsIn(folder, names);
        try
        {
            Claim(targets, force);
        }
        finally
        {
            Release(targets);
        }
    }

    private static void RefuseWhatIsNoFolder(string folder)
    {
        for (var part = folder; part is not null; part = Path.GetDirectoryName(part))
        {
            if (File.Exists(part))
            {
                throw new ScaffoldingException($"Nothing was written, since {part} is a file. Give a folder with --output.");
            }
        }

        if (Path.GetPathRoot(folder) is { Length: > 0 } root && !Directory.Exists(root))
        {
            throw new ScaffoldingException($"Nothing was written, since there is no {root}. Give a folder with --output.");
        }
    }

    /// <summary>Writes the files, or none if one of them exists that may not be replaced.</summary>
    /// <param name="folder">The folder, created if needed.</param>
    /// <param name="files">The files to write.</param>
    /// <param name="force">Whether files the tool generated before are replaced.</param>
    /// <exception cref="ScaffoldingException">
    /// A file may not be replaced, or writing failed. The message says which files were written, if any.
    /// </exception>
    public static WrittenFiles Write(string folder, IReadOnlyList<ScaffoldedFile> files, bool force)
    {
        RefuseTheSameNameTwice(files);
        var targets = TargetsIn(folder, files.Select(f => f.Name));
        try
        {
            Claim(targets, force);
            WriteAll(folder, [.. targets.Zip(files, (target, file) => (target, Encoding.UTF8.GetBytes(file.Content)))]);
        }
        finally
        {
            Release(targets);
        }

        return new WrittenFiles(targets.Select(t => t.Path).ToList(), LeftOver(folder, files));
    }

    /// <summary>Two names differing only in casing are one file on Windows and macOS: the second would replace the first.</summary>
    private static void RefuseTheSameNameTwice(IReadOnlyList<ScaffoldedFile> files)
    {
        var same = files.GroupBy(f => f.Name, StringComparer.OrdinalIgnoreCase).FirstOrDefault(g => g.Count() > 1);
        if (same is not null)
        {
            throw new ScaffoldingException(
                $"Nothing was written, since {string.Join(" and ", same.Select(f => f.Name))} would be the same file. Name one of the classes differently.");
        }
    }

    private static List<Target> TargetsIn(string folder, IEnumerable<string> names) =>
        names.Select(name => new Target(Path.GetFullPath(Path.Combine(folder, name)))).ToList();

    /// <summary>Makes sure that every file may be written. Those that are replaced are open from then on, until <see cref="Release"/>.</summary>
    private static void Claim(List<Target> targets, bool force)
    {
        if (force)
        {
            OpenGenerated(targets);
        }
        else
        {
            RefuseExisting(targets);
        }
    }

    private static void Release(List<Target> targets) => targets.ForEach(t => t.Existing?.Dispose());

    private static void RefuseExisting(List<Target> targets)
    {
        var existing = targets.Where(t => Path.Exists(t.Path)).Select(t => t.Path).ToList();
        if (existing.Count > 0)
        {
            throw new ScaffoldingException(
                $"Nothing was written, since these files exist already: {string.Join(", ", existing)}. Pass --force to replace files this tool generated.");
        }
    }

    /// <summary>
    /// Opens the files that exist, and keeps them open until they are written: the file whose header was checked is then
    /// the file that is written, also if another takes its name meanwhile.
    /// </summary>
    private static void OpenGenerated(List<Target> targets)
    {
        var refused = new List<string>();
        foreach (var target in targets)
        {
            try
            {
                target.Existing = new FileStream(target.Path, FileMode.Open, FileAccess.ReadWrite, FileShare.Read, Unbuffered);
                if (!IsGenerated(target.Existing))
                {
                    refused.Add(target.Path);
                }
            }
            catch (Exception missing) when (missing is FileNotFoundException or DirectoryNotFoundException)
            {
                // To be created.
            }
            catch (Exception failure) when (failure is IOException or UnauthorizedAccessException)
            {
                throw new ScaffoldingException($"Nothing was written, since {target.Path} cannot be replaced: {failure.Message}", failure);
            }
        }

        if (refused.Count > 0)
        {
            throw new ScaffoldingException(
                $"Nothing was written, since these files do not start with this tool's header, so they may be your own: {string.Join(", ", refused)}. " +
                "Move them, or write to another folder with --output.");
        }
    }

    /// <summary>
    /// Writes the files, new ones first, and those all or none: creating one fails if its name is too long, or a file has turned up in its place, and then nothing is replaced yet, and
    /// no class is left behind that no List Context has.
    /// </summary>
    private static void WriteAll(string folder, IReadOnlyList<(Target Target, byte[] Content)> files)
    {
        Create(folder, [.. files.Where(f => f.Target.Existing is null).Select(f => (f.Target.Path, f.Content))]);
        var written = files.Where(f => f.Target.Existing is null).Select(f => f.Target.Path).ToList();
        foreach (var (target, content) in files)
        {
            if (target.Existing is not { } file)
            {
                continue;
            }

            try
            {
                // Written over what is there and cut off last, so a file only partly replaced still starts with the header.
                file.Position = 0;
                file.Write(content);
                file.SetLength(content.Length);
            }
            catch (Exception failure)
            {
                var others = written.Count == 0 ? "No other file was written." : $"Before that, these files were written: {string.Join(", ", written)}.";
                throw new ScaffoldingException($"Writing {target.Path} failed, so it may be incomplete: {failure.Message} {others}", failure);
            }

            written.Add(target.Path);
        }
    }

    /// <summary>Creates files, each only if there is none of its name. All are open until the last is written, so what is deleted if that fails is what was created here.</summary>
    private static void Create(string folder, IReadOnlyList<(string Path, byte[] Content)> files)
    {
        var created = new List<FileStream>();
        var path = folder;
        try
        {
            Directory.CreateDirectory(folder);
            foreach (var file in files)
            {
                path = file.Path;
                created.Add(new FileStream(path, FileMode.CreateNew, FileAccess.Write, FileShare.Read, Unbuffered));
            }

            foreach (var (file, (_, content)) in created.Zip(files))
            {
                path = file.Name;
                file.Write(content);
            }
        }
        catch (Exception failure)
        {
            foreach (var file in created)
            {
                file.Dispose();
                File.Delete(file.Name);
            }

            throw new ScaffoldingException($"Nothing was written: {path} could not be created: {failure.Message}", failure);
        }
        finally
        {
            created.ForEach(file => file.Dispose());
        }
    }

    /// <summary>The files in the folder that the tool generated before, and not now.</summary>
    private static List<LeftOverFile> LeftOver(string folder, IReadOnlyList<ScaffoldedFile> files)
    {
        var present = Directory.GetFiles(folder, "*.cs").ToDictionary(p => Path.GetFileName(p), StringComparer.Ordinal);

        // A file written over one whose name differs in casing keeps the old name, where the file system ignores casing.
        var now = files
            .Select(f => present.ContainsKey(f.Name) ? f.Name : present.Keys.FirstOrDefault(p => p.Equals(f.Name, StringComparison.OrdinalIgnoreCase)))
            .ToHashSet(StringComparer.Ordinal);
        return present
            .Where(p => !now.Contains(p.Key))
            .Select(p => Path.GetFullPath(p.Value))
            .Order(StringComparer.Ordinal)
            .Select(GeneratedAt)
            .OfType<LeftOverFile>()
            .ToList();
    }

    private static LeftOverFile? GeneratedAt(string path)
    {
        try
        {
            using var reader = new StreamReader(OpenToRead(path));
            var content = reader.ReadToEnd();
            return ScaffoldedFile.IsGenerated(new StringReader(content)) ? new LeftOverFile(path, content) : null;
        }
        catch (Exception failure) when (failure is IOException or UnauthorizedAccessException)
        {
            return null; // Only reported on, and everything is written by now.
        }
    }

    /// <summary>Opens a file so that nobody is kept from saving or moving it meanwhile.</summary>
    private static FileStream OpenToRead(string path) => new(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete);

    private static bool IsGenerated(FileStream file)
    {
        using var reader = new StreamReader(file, leaveOpen: true);
        return ScaffoldedFile.IsGenerated(reader);
    }

    /// <summary>A file to write.</summary>
    private sealed class Target(string path)
    {
        public string Path { get; } = path;

        /// <summary>The generated file it replaces, open; <c>null</c> if there is none.</summary>
        public FileStream? Existing { get; set; }
    }
}

/// <summary>What <see cref="OutputFolder"/> did, in full paths.</summary>
/// <param name="Files">Every file written.</param>
/// <param name="LeftOver">Files in the folder that the tool generated before, and not this time. They are left as they are.</param>
internal sealed record WrittenFiles(IReadOnlyList<string> Files, IReadOnlyList<LeftOverFile> LeftOver);
