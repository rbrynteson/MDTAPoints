namespace MDTAPoints.Core;

public sealed record StoredEvent(int Id, string Name, string EventKind, string Division);

public static class ManualEventMatcher
{
    /// <summary>Finds the event a hand-entered result belongs to, or null when the tournament needs a new event.</summary>
    public static int? Find(string eventKind, string eventName, IEnumerable<StoredEvent> events)
    {
        var sameKind = events.Where(item => item.EventKind == eventKind).ToList();
        var name = eventName.Trim();
        var exact = sameKind.FirstOrDefault(item => string.Equals(item.Name.Trim(), name, StringComparison.OrdinalIgnoreCase));
        if (exact is not null)
        {
            return exact.Id;
        }

        var division = EventClassifier.ClassifyDivision(name).ToString();
        var house = EventClassifier.IsHouse(name);
        var similar = sameKind
            .Where(item => item.Division == division && EventClassifier.IsHouse(item.Name) == house)
            .ToList();
        if (similar.Count > 1)
        {
            throw new InvalidOperationException(
                $"More than one event could be \"{name}\". Enter the event name exactly: {string.Join(", ", similar.Select(item => item.Name))}.");
        }

        return similar.Count == 1 ? similar[0].Id : null;
    }
}
