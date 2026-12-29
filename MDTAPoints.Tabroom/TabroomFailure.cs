using System.Net;
using System.Text.Json;

namespace MDTAPoints.Tabroom;

/// <summary>Explains the ways Tabroom can fail to answer, so an admin sees a message instead of an error page.</summary>
public static class TabroomFailure
{
    public static bool Matches(Exception ex) =>
        ex is HttpRequestException or InvalidDataException or JsonException || IsTimeout(ex);

    public static string Describe(Exception ex, string otherwise) => ex switch
    {
        _ when IsTimeout(ex) => "Tabroom took too long to answer. Try again in a few minutes.",
        JsonException => "Tabroom sent a response this site could not read. It may be down for maintenance. Try again later.",
        HttpRequestException { StatusCode: null } => "This site could not reach Tabroom. Try again in a few minutes.",
        HttpRequestException { StatusCode: HttpStatusCode.TooManyRequests or >= HttpStatusCode.InternalServerError } busy =>
            $"Tabroom is having trouble (HTTP {(int)busy.StatusCode!}). Try again in a few minutes.",
        _ => otherwise
    };

    // HttpClient reports its own timeout this way. A request the visitor cancelled has no TimeoutException inside.
    private static bool IsTimeout(Exception ex) => ex is TaskCanceledException { InnerException: TimeoutException };
}
