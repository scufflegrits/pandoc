using System.Text;
using System.Text.RegularExpressions;

namespace RoundTrip.Outline;

static class FlattenCommand
{
    public static int Run(string[] args)
    {
        if (args.Length != 2)
        {
            Console.WriteLine("RoundTrip flatten <project-folder> <new-output.md>");
            return args is ["-h" or "--help"] ? 0 : 2;
        }
        try
        {
            string root = Path.GetFullPath(args[0]);
            string output = Path.GetFullPath(args[1]);
            string destination = Path.GetDirectoryName(output)!;
            if (!output.EndsWith(".md", StringComparison.OrdinalIgnoreCase) ||
                Path.GetRelativePath(root, output).Equals("body.md", StringComparison.OrdinalIgnoreCase) ||
                File.Exists(output) || Directory.Exists(output) || !Directory.Exists(destination))
            {
                Console.Error.WriteLine($"Choose a new .md file in an existing folder. Keep body.md reserved: {args[1]}");
                return 2;
            }

            var reader = new ProjectReader(root);
            var project = reader.Read();
            var modules = ProjectLayout.Read(reader, project).ToList();
            var errors = ProjectChecks.Validate(reader, project, modules, root);
            foreach (var error in errors)
                Console.Error.WriteLine($"{error.Origin} ({error.Section}): {error.Message} {error.Fix}");
            if (errors.Count != 0) return 1;
            Publish(output, MarkdownAssembly.Lines(modules, root, destination));
            foreach (var warning in project.Warnings)
                Console.Error.WriteLine($"warning {warning.Code} {warning.Origin}: {warning.Message} {warning.Fix}");
            Console.WriteLine($"Wrote {args[1]}");
            return 0;
        }
        catch (OutlineError e)
        {
            Console.Error.WriteLine($"{e.Origin}: {e.Message}");
            return 1;
        }
        catch (Exception e) when (e is IOException or InvalidDataException or ArgumentException
                                  or NotSupportedException or UnauthorizedAccessException or RegexMatchTimeoutException)
        {
            Console.Error.WriteLine(e.Message);
            return 1;
        }
    }

    static void Publish(string output, IEnumerable<BodyLine> lines)
    {
        string stage = Path.Combine(Path.GetDirectoryName(output)!, $".roundtrip-{Guid.NewGuid():N}.tmp");
        var file = new FileStream(stage, FileMode.CreateNew, FileAccess.Write);
        try
        {
            using (file)
            using (var writer = new StreamWriter(file, new UTF8Encoding(false)) { NewLine = "\n" })
                foreach (var line in lines)
                    writer.WriteLine(line.Text);
            File.Move(stage, output, overwrite: false);
        }
        catch
        {
            File.Delete(stage);
            throw;
        }
    }
}
