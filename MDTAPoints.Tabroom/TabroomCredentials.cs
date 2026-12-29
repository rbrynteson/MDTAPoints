namespace MDTAPoints.Tabroom;

public sealed class TabroomCredentials
{
    public string? Username { get; init; }
    public string? Password { get; init; }

    public bool IsConfigured =>
        !string.IsNullOrWhiteSpace(Username) && !string.IsNullOrWhiteSpace(Password);
}
