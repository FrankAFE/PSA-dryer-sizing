namespace DryerSizingApp;

/// <summary>
/// Reads CSV data embedded in the assembly so the app can be distributed as a single exe (no extra files).
/// </summary>
public static class EmbeddedData
{
    /// <summary>Read all lines from an embedded CSV, or from the data folder if the file exists there (for development).</summary>
    public static string[] ReadAllLines(string fileName)
    {
        // Optional: allow override from data folder next to exe (e.g. for testing)
        var dataFolder = Path.Combine(AppContext.BaseDirectory, "data");
        var filePath = Path.Combine(dataFolder, fileName);
        if (File.Exists(filePath))
            return File.ReadAllLines(filePath);

        var asm = System.Reflection.Assembly.GetExecutingAssembly();
        var resourceName = asm.GetManifestResourceNames()
            .FirstOrDefault(n => n.EndsWith("." + fileName, StringComparison.OrdinalIgnoreCase));
        if (resourceName == null)
            return Array.Empty<string>();

        using var stream = asm.GetManifestResourceStream(resourceName);
        if (stream == null) return Array.Empty<string>();
        using var reader = new StreamReader(stream);
        var list = new List<string>();
        while (reader.ReadLine() is { } line) list.Add(line);
        return list.ToArray();
    }
}
