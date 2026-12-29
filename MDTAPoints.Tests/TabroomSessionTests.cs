using System.Net;
using MDTAPoints.Tabroom;

namespace MDTAPoints.Tests;

public class TabroomSessionTests
{
    [Fact]
    public void Cookie_parser_reads_the_session_token_and_max_age()
    {
        var found = TabroomCookie.TryParse(
            "TabroomToken=abc=def; Path=/; Max-Age=3600; HttpOnly",
            out var value,
            out var expires);

        Assert.True(found);
        Assert.Equal("abc=def", value);
        Assert.NotNull(expires);
        Assert.InRange(expires!.Value, DateTimeOffset.UtcNow.AddMinutes(50), DateTimeOffset.UtcNow.AddMinutes(70));
    }

    [Fact]
    public void Cookie_parser_ignores_other_cookies()
    {
        var found = TabroomCookie.TryParse("session=nope; Path=/", out _, out _);

        Assert.False(found);
    }

    [Fact]
    public async Task Configured_account_signs_in_before_reading_results()
    {
        var handler = new ScriptHandler();
        handler.Enqueue(_ => LoginOk());
        handler.Enqueue(request =>
        {
            Assert.Equal("TabroomToken=abc123", Cookie(request));
            return Json(HttpStatusCode.OK, "{\"1\":{}}");
        });
        var client = Client(handler, configured: true);

        var json = await client.GetEventsJsonAsync(41532, CancellationToken.None);

        Assert.Equal("{\"1\":{}}", json);
        Assert.Equal("/v1/auth/login", handler.Calls[0].Path);
        Assert.Equal("/v1/rest/tourns/41532/results", handler.Calls[1].Path);
    }

    [Fact]
    public async Task Missing_account_reports_that_results_require_sign_in()
    {
        var handler = new ScriptHandler();
        handler.Enqueue(_ => new HttpResponseMessage(HttpStatusCode.Unauthorized));
        var client = Client(handler, configured: false);

        var error = await Assert.ThrowsAsync<TabroomAuthException>(() => client.GetEventsJsonAsync(41532, CancellationToken.None));

        Assert.Equal(TabroomSession.SignInRequiredMessage, error.Message);
        Assert.Single(handler.Calls);
    }

    [Fact]
    public async Task Rejected_password_does_not_open_a_session()
    {
        var handler = new ScriptHandler();
        handler.Enqueue(_ => new HttpResponseMessage(HttpStatusCode.Unauthorized));
        var client = Client(handler, configured: false);

        var error = await Assert.ThrowsAsync<TabroomAuthException>(() =>
            client.SignInAsync("coach@example.com", "nope", CancellationToken.None));

        Assert.Equal(TabroomSession.RejectedAccountMessage, error.Message);
        Assert.False(client.HasResultAccess);
    }

    private static TabroomClient Client(ScriptHandler handler, bool configured)
    {
        var http = new HttpClient(handler) { BaseAddress = new Uri(TabroomClient.DefaultBaseUrl) };
        return new TabroomClient(
            http,
            new TabroomSession(),
            new TabroomCredentials
            {
                Username = configured ? "coach@example.com" : null,
                Password = configured ? "secret" : null
            });
    }

    private static HttpResponseMessage LoginOk()
    {
        var response = Json(HttpStatusCode.OK, "{\"Person\":{\"id\":1,\"email\":\"coach@example.com\"}}");
        response.Headers.TryAddWithoutValidation("Set-Cookie", "TabroomToken=abc123; Path=/; Max-Age=3600; HttpOnly");
        return response;
    }

    private static HttpResponseMessage Json(HttpStatusCode status, string body) =>
        new(status) { Content = new StringContent(body) };

    private static string? Cookie(HttpRequestMessage request) =>
        request.Headers.TryGetValues("Cookie", out var values) ? string.Join(";", values) : null;

    private sealed class ScriptHandler : HttpMessageHandler
    {
        private readonly Queue<Func<HttpRequestMessage, HttpResponseMessage>> _responses = new();
        public List<(string Path, string? Cookie)> Calls { get; } = new();

        public void Enqueue(Func<HttpRequestMessage, HttpResponseMessage> next) => _responses.Enqueue(next);

        protected override Task<HttpResponseMessage> SendAsync(HttpRequestMessage request, CancellationToken cancellationToken)
        {
            Calls.Add((request.RequestUri!.AbsolutePath, Cookie(request)));
            return Task.FromResult(_responses.Dequeue()(request));
        }
    }
}
