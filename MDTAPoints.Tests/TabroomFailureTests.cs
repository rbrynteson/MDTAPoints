using System.Net;
using System.Text.Json;
using MDTAPoints.Tabroom;

namespace MDTAPoints.Tests;

public class TabroomFailureTests
{
    public static TheoryData<Exception, string> Failures => new()
    {
        { new TaskCanceledException("timed out", new TimeoutException()), "took too long" },
        { new JsonException(), "could not read" },
        { new HttpRequestException("no such host"), "could not reach" },
        { new HttpRequestException("down", null, HttpStatusCode.ServiceUnavailable), "HTTP 503" },
        { new HttpRequestException("slow down", null, HttpStatusCode.TooManyRequests), "HTTP 429" },
        { new HttpRequestException("missing", null, HttpStatusCode.NotFound), "wrong id" },
        { new InvalidDataException(), "wrong id" }
    };

    [Theory]
    [MemberData(nameof(Failures))]
    public void Each_failure_gets_a_message(Exception failure, string expected)
    {
        Assert.True(TabroomFailure.Matches(failure));
        Assert.Contains(expected, TabroomFailure.Describe(failure, "wrong id"), StringComparison.Ordinal);
    }

    [Fact]
    public void Other_errors_are_not_blamed_on_Tabroom()
    {
        Assert.False(TabroomFailure.Matches(new TaskCanceledException()));
        Assert.False(TabroomFailure.Matches(new NullReferenceException()));
    }

    [Fact]
    public void A_web_page_instead_of_results_is_a_Tabroom_failure()
    {
        var error = Assert.ThrowsAny<Exception>(() => TabroomParser.ParseEvents("<html>Down for maintenance</html>"));

        Assert.True(TabroomFailure.Matches(error));
    }
}
