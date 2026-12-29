using System.Net;

namespace MDTAPoints.Tabroom;

public sealed class TabroomClient
{
    public const string DefaultBaseUrl = "https://api.tabroom.com/v1/rest/";
    public const string LoginUrl = "https://api.tabroom.com/v1/auth/login";

    private readonly HttpClient _http;
    private readonly TabroomSession _session;
    private readonly TabroomCredentials _credentials;

    public TabroomClient(HttpClient http, TabroomSession session, TabroomCredentials credentials)
    {
        _http = http;
        _session = session;
        _credentials = credentials;
    }

    public bool HasResultAccess => _session.IsSignedIn || _credentials.IsConfigured;

    public Task SignInAsync(string username, string password, CancellationToken cancellationToken) =>
        _session.SignInAsync(_http, username, password, cancellationToken);

    public Task<string> GetTournamentJsonAsync(int tournamentId, CancellationToken cancellationToken) =>
        GetAsync(TournamentPath(tournamentId), authenticate: false, cancellationToken);

    public Task<string> GetEventsJsonAsync(int tournamentId, CancellationToken cancellationToken) =>
        GetAsync($"{TournamentPath(tournamentId)}/results", authenticate: true, cancellationToken);

    public Task<string> GetResultJsonAsync(int tournamentId, int resultSetId, CancellationToken cancellationToken) =>
        GetAsync($"{TournamentPath(tournamentId)}/results/{resultSetId}", authenticate: true, cancellationToken);

    private async Task<string> GetAsync(string relativePath, bool authenticate, CancellationToken cancellationToken)
    {
        if (authenticate)
        {
            await _session.EnsureAsync(_http, _credentials, cancellationToken);
        }

        using var first = await SendGetAsync(relativePath, authenticate, cancellationToken);
        if (first.StatusCode != HttpStatusCode.Unauthorized || !authenticate)
        {
            return await ReadAsync(first, cancellationToken);
        }

        _session.Invalidate();
        if (_credentials.IsConfigured)
        {
            await _session.EnsureAsync(_http, _credentials, cancellationToken);
        }
        else if (!_session.IsSignedIn)
        {
            throw new TabroomAuthException(TabroomSession.SignInRequiredMessage);
        }

        using var second = await SendGetAsync(relativePath, authenticate, cancellationToken);
        if (second.StatusCode == HttpStatusCode.Unauthorized)
        {
            throw new TabroomAuthException("Tabroom refused the results request. Sign in again.");
        }

        return await ReadAsync(second, cancellationToken);
    }

    private async Task<HttpResponseMessage> SendGetAsync(string relativePath, bool authenticate, CancellationToken cancellationToken)
    {
        using var request = new HttpRequestMessage(HttpMethod.Get, relativePath);
        if (authenticate && _session.Token is string token)
        {
            request.Headers.TryAddWithoutValidation("Cookie", TabroomCookie.Header(token));
        }

        return await _http.SendAsync(request, cancellationToken);
    }

    private static async Task<string> ReadAsync(HttpResponseMessage response, CancellationToken cancellationToken)
    {
        if (response.StatusCode == HttpStatusCode.Unauthorized)
        {
            throw new TabroomAuthException(TabroomSession.SignInRequiredMessage);
        }

        response.EnsureSuccessStatusCode();
        return await response.Content.ReadAsStringAsync(cancellationToken);
    }

    private static string TournamentPath(int tournamentId) => $"tourns/{tournamentId}";
}
