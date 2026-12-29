using System.Net;
using System.Text;
using System.Text.Json;

namespace MDTAPoints.Tabroom;

public sealed class TabroomSession
{
    public const string SignInRequiredMessage = "Tabroom requires a signed-in account before it will return results.";
    public const string RejectedAccountMessage = "Tabroom rejected that account. Check the email and password.";
    public const string RejectedConfigMessage = "Tabroom rejected the configured account. Check Tabroom:Username and Tabroom:Password.";

    private readonly SemaphoreSlim _gate = new(1, 1);
    private string? _token;
    private DateTimeOffset _expires = DateTimeOffset.MinValue;

    public bool IsSignedIn => _token is not null && _expires > DateTimeOffset.UtcNow.AddMinutes(1);

    public string? Token => IsSignedIn ? _token : null;

    public void Invalidate()
    {
        _gate.Wait();
        try
        {
            Clear();
        }
        finally
        {
            _gate.Release();
        }
    }

    public async Task EnsureAsync(HttpClient http, TabroomCredentials credentials, CancellationToken cancellationToken)
    {
        if (IsSignedIn || !credentials.IsConfigured)
        {
            return;
        }

        await _gate.WaitAsync(cancellationToken);
        try
        {
            if (IsSignedIn || !credentials.IsConfigured)
            {
                return;
            }

            await LoginCoreAsync(http, credentials.Username!, credentials.Password!, RejectedConfigMessage, cancellationToken);
        }
        finally
        {
            _gate.Release();
        }
    }

    public async Task SignInAsync(HttpClient http, string username, string password, CancellationToken cancellationToken)
    {
        await _gate.WaitAsync(cancellationToken);
        try
        {
            await LoginCoreAsync(http, username, password, RejectedAccountMessage, cancellationToken);
        }
        finally
        {
            _gate.Release();
        }
    }

    private async Task LoginCoreAsync(
        HttpClient http,
        string username,
        string password,
        string rejectedMessage,
        CancellationToken cancellationToken)
    {
        if (string.IsNullOrWhiteSpace(username) || string.IsNullOrWhiteSpace(password))
        {
            throw new TabroomAuthException(SignInRequiredMessage);
        }

        using var request = new HttpRequestMessage(HttpMethod.Post, TabroomClient.LoginUrl)
        {
            Content = new StringContent(
                JsonSerializer.Serialize(new Dictionary<string, string>
                {
                    ["username"] = username.Trim(),
                    ["password"] = password
                }),
                Encoding.UTF8,
                "application/json")
        };
        using var response = await http.SendAsync(request, cancellationToken);
        if (response.StatusCode == HttpStatusCode.Unauthorized)
        {
            throw new TabroomAuthException(rejectedMessage);
        }

        if (!response.IsSuccessStatusCode)
        {
            throw new TabroomAuthException($"Tabroom login failed (HTTP {(int)response.StatusCode}).");
        }

        if (!TabroomCookie.TryRead(response, out var token, out var expires))
        {
            throw new TabroomAuthException("Tabroom signed in but did not return a session.");
        }

        _token = token;
        _expires = expires ?? DateTimeOffset.UtcNow.AddHours(8);
    }

    private void Clear()
    {
        _token = null;
        _expires = DateTimeOffset.MinValue;
    }
}
