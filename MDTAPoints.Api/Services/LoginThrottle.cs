namespace MDTAPoints.Api.Services;

/// <summary>Limits password guesses. Counts are kept in memory, so they start over when the site restarts.</summary>
public sealed class LoginThrottle
{
    public const int AttemptsPerAddress = 5;
    public const int AttemptsPerAccount = 50;
    public static readonly TimeSpan Window = TimeSpan.FromMinutes(15);
    private const int MaxTracked = 10000;

    private readonly TimeProvider _time;
    private readonly object _gate = new();
    private readonly Dictionary<(string Account, string? Address), (int Count, DateTimeOffset Ends)> _attempts = new();

    public LoginThrottle(TimeProvider time)
    {
        _time = time;
    }

    /// <summary>Counts an attempt before the password is checked, so guesses sent at the same time are all counted.</summary>
    public bool TryBegin(string account, string address)
    {
        lock (_gate)
        {
            var now = _time.GetUtcNow();
            var fromAddress = Current((account, address), now);
            var fromAnywhere = Current((account, null), now);
            if (fromAddress.Count >= AttemptsPerAddress || fromAnywhere.Count >= AttemptsPerAccount)
            {
                return false;
            }

            MakeRoom(now);
            _attempts[(account, address)] = (fromAddress.Count + 1, fromAddress.Ends);
            _attempts[(account, null)] = (fromAnywhere.Count + 1, fromAnywhere.Ends);
            return true;
        }
    }

    public void Succeeded(string account, string address)
    {
        lock (_gate)
        {
            _attempts.Remove((account, address));
            _attempts.Remove((account, null));
        }
    }

    private (int Count, DateTimeOffset Ends) Current((string, string?) key, DateTimeOffset now) =>
        _attempts.TryGetValue(key, out var found) && found.Ends > now ? found : (0, now + Window);

    private void MakeRoom(DateTimeOffset now)
    {
        if (_attempts.Count < MaxTracked)
        {
            return;
        }

        foreach (var key in _attempts.Where(pair => pair.Value.Ends <= now).Select(pair => pair.Key).ToList())
        {
            _attempts.Remove(key);
        }

        if (_attempts.Count >= MaxTracked)
        {
            // Drop the oldest tenth at once so a flood of made-up names does not sort the list on every request.
            foreach (var key in _attempts.OrderBy(pair => pair.Value.Ends).Take(MaxTracked / 10).Select(pair => pair.Key).ToList())
            {
                _attempts.Remove(key);
            }
        }
    }
}
