sealed record LintRule(string Title, string Category, string Owner, string Explanation,
    string Action, string Impact)
{
    static readonly Dictionary<(string Code, string Severity), LintRule> Rules = Load();

    public static LintRule Get(string code, string severity) => Rules[(code, severity)];

    static Dictionary<(string, string), LintRule> Load()
    {
        using var stream = typeof(LintRule).Assembly.GetManifestResourceStream("RoundTrip.Lint.rules.tsv")
            ?? throw new InvalidDataException("Missing embedded lint catalog.");
        using var reader = new StreamReader(stream);
        Dictionary<(string, string), LintRule> rules = [];
        while (reader.ReadLine() is string line)
        {
            if (line.Split('\t') is not [var code, var level, var title, var category,
                var owner, var why, var action, var impact])
                throw new InvalidDataException("Invalid embedded lint rule.");
            rules.Add((code, level), new(title, category, owner, why, action, impact));
        }
        return rules;
    }
}
