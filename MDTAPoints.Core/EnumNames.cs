namespace MDTAPoints.Core;

public static class EnumNames
{
    /// <summary>Reads an exact name, ignoring case. Enum.TryParse also accepts any number and combined names.</summary>
    public static bool TryRead<T>(string? text, out T value) where T : struct, Enum
    {
        foreach (var known in Enum.GetValues<T>())
        {
            if (string.Equals(known.ToString(), text?.Trim(), StringComparison.OrdinalIgnoreCase))
            {
                value = known;
                return true;
            }
        }

        value = default;
        return false;
    }

    public static T Read<T>(string? text, string label) where T : struct, Enum =>
        TryRead<T>(text, out var value)
            ? value
            : throw new InvalidOperationException($"Unknown {label}. Use one of: {string.Join(", ", Enum.GetNames<T>())}.");
}
