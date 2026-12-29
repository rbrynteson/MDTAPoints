using System.Security.Claims;
using MDTAPoints.Api.Data;
using MDTAPoints.Api.Services;
using MDTAPoints.Core;
using MDTAPoints.Tabroom;
using Microsoft.AspNetCore.Authentication;
using Microsoft.AspNetCore.Authentication.Cookies;
using Microsoft.AspNetCore.Http.Features;

var builder = WebApplication.CreateBuilder(args);

builder.Services.AddRazorPages(options =>
{
    options.Conventions.AuthorizeFolder("/Admin");
});
builder.Services.AddAuthentication(CookieAuthenticationDefaults.AuthenticationScheme)
    .AddCookie(options =>
    {
        options.LoginPath = "/Login";
        options.LogoutPath = "/Logout";
        options.Cookie.HttpOnly = true;
        options.Cookie.SameSite = SameSiteMode.Lax;
        options.Cookie.SecurePolicy = CookieSecurePolicy.SameAsRequest;
        options.ExpireTimeSpan = TimeSpan.FromHours(8);
        options.SlidingExpiration = true;
        options.Events.OnValidatePrincipal = async context =>
        {
            // A removed user is signed out on the next request instead of when the cookie expires.
            var database = context.HttpContext.RequestServices.GetRequiredService<CupDatabase>();
            if (!int.TryParse(context.Principal?.FindFirstValue(ClaimTypes.NameIdentifier), out var userId)
                || !await database.UserExistsAsync(userId, context.HttpContext.RequestAborted))
            {
                context.RejectPrincipal();
                await context.HttpContext.SignOutAsync(CookieAuthenticationDefaults.AuthenticationScheme);
            }
        };
    });
builder.Services.AddAuthorization();
builder.Services.Configure<FormOptions>(options =>
{
    // A review posts a field for every place, note, elim count, and competitor.
    options.ValueCountLimit = 50000;
});
builder.Services.AddSingleton(new LoginThrottle(TimeProvider.System));
builder.Services.AddSingleton<SchemaMigrator>();
builder.Services.AddScoped<CupDatabase>();
builder.Services.AddSingleton(new TabroomCredentials
{
    Username = builder.Configuration["Tabroom:Username"],
    Password = builder.Configuration["Tabroom:Password"]
});
builder.Services.AddSingleton<TabroomSession>();
builder.Services.AddHttpClient<TabroomClient>(client =>
{
    client.BaseAddress = new Uri(TabroomClient.DefaultBaseUrl);
    client.Timeout = TimeSpan.FromSeconds(60);
    client.DefaultRequestHeaders.UserAgent.ParseAdd("MDTAPoints/1.0");
})
.ConfigurePrimaryHttpMessageHandler(() => new SocketsHttpHandler
{
    // Leave Set-Cookie on the login response so the session cookie can be stored.
    UseCookies = false
});
builder.Services.AddScoped<TabroomImportService>();

var app = builder.Build();

using (var scope = app.Services.CreateScope())
{
    var migrator = scope.ServiceProvider.GetRequiredService<SchemaMigrator>();
    await migrator.ApplyAsync(CancellationToken.None);
    var database = scope.ServiceProvider.GetRequiredService<CupDatabase>();
    await database.SeedAdminAsync(app.Configuration, CancellationToken.None);
    await database.ReclassifyStoredDivisionsAsync(CancellationToken.None);
}

if (!app.Environment.IsDevelopment())
{
    app.UseExceptionHandler("/Error");
    app.UseHsts();
}

app.UseHttpsRedirection();
app.UseStaticFiles();
app.UseRouting();
app.UseAuthentication();
app.UseAuthorization();

app.MapGet("/api/standings/individuals", async (string? eventKind, int? season, ClaimsPrincipal user, CupDatabase database, CancellationToken cancellationToken) =>
{
    var chosen = await database.ChooseSeasonAsync(season, cancellationToken);
    var standings = StandingsCalculator.Calculate(await database.LoadSeasonAsync(chosen.Season, cancellationToken));
    var rows = standings.Individuals.AsEnumerable();
    if (Enum.TryParse<EventKind>(eventKind, true, out var kind))
    {
        rows = rows.Where(row => row.Event == kind);
    }

    if (user.Identity?.IsAuthenticated != true)
    {
        rows = rows.Select(row => row.WithoutGraduationYear());
    }

    return Results.Ok(rows);
});
app.MapGet("/api/standings/teams", async (string? eventKind, int? season, CupDatabase database, CancellationToken cancellationToken) =>
{
    var chosen = await database.ChooseSeasonAsync(season, cancellationToken);
    var standings = StandingsCalculator.Calculate(await database.LoadSeasonAsync(chosen.Season, cancellationToken));
    var rows = standings.Teams.AsEnumerable();
    if (Enum.TryParse<EventKind>(eventKind, true, out var kind))
    {
        rows = rows.Where(row => row.Event == kind);
    }

    return Results.Ok(rows);
});

var adminApi = app.MapGroup("/api").RequireAuthorization();
adminApi.MapGet("/tournaments", async (CupDatabase database, CancellationToken cancellationToken) =>
    Results.Ok(await database.ListTournamentsAsync(cancellationToken)));
adminApi.MapGet("/tournaments/{id:int}", async (int id, CupDatabase database, CancellationToken cancellationToken) =>
{
    var tournament = await database.GetTournamentAsync(id, cancellationToken);
    return tournament is null ? Results.NotFound() : Results.Ok(tournament);
});
adminApi.MapPost("/imports/tabroom", async (TabroomImportRequest request, TabroomImportService imports, CancellationToken cancellationToken) =>
{
    if (request.EventIds is { Count: 0 })
    {
        return Results.BadRequest(new { error = "Choose at least one event." });
    }

    try
    {
        var outcome = await imports.ImportAsync(request.TournamentId, request.EventIds, cancellationToken);
        return Results.Ok(outcome);
    }
    catch (InvalidOperationException ex)
    {
        return Results.BadRequest(new { error = ex.Message });
    }
    catch (Exception ex) when (ex is TabroomAuthException || TabroomFailure.Matches(ex))
    {
        var error = ex is TabroomAuthException ? ex.Message : TabroomFailure.Describe(ex, "Tabroom did not return that tournament.");
        return Results.Json(new { error }, statusCode: StatusCodes.Status502BadGateway);
    }
});
adminApi.MapPost("/imports/{id:int}/publish", async (int id, CupDatabase database, CancellationToken cancellationToken) =>
{
    try
    {
        await database.PublishAsync(id, cancellationToken);
        return Results.Ok();
    }
    catch (InvalidOperationException ex)
    {
        return Results.BadRequest(new { error = ex.Message });
    }
});
adminApi.MapPost("/tournaments", async (CreateTournamentRequest request, CupDatabase database, CancellationToken cancellationToken) =>
{
    try
    {
        var id = await database.CreateManualAsync(request.Name, request.StartDate, request.State, request.Kind, cancellationToken);
        return Results.Ok(new { id });
    }
    catch (InvalidOperationException ex)
    {
        return Results.BadRequest(new { error = ex.Message });
    }
});
adminApi.MapPost("/tournaments/{id:int}/entries", async (int id, CreateEntryRequest request, CupDatabase database, CancellationToken cancellationToken) =>
{
    try
    {
        await database.AddEntryAsync(id, request.EventKind, request.EventName, request.Place, request.School, request.Competitors, request.Prelim, request.ElimWins, request.ReachedFinals, request.ReachedSemis, request.QualifiedToState, cancellationToken);
        return Results.Ok();
    }
    catch (InvalidOperationException ex)
    {
        return Results.BadRequest(new { error = ex.Message });
    }
});
adminApi.MapPatch("/tournaments/{id:int}", async (int id, PatchTournamentRequest request, CupDatabase database, CancellationToken cancellationToken) =>
{
    try
    {
        var kind = EnumNames.Read<TournamentKind>(request.Kind, "tournament type");
        await database.SaveReviewAsync(id, new ReviewUpdate { Kind = kind.ToString() }, cancellationToken);
        return Results.Ok();
    }
    catch (InvalidOperationException ex)
    {
        return Results.BadRequest(new { error = ex.Message });
    }
});
adminApi.MapPatch("/students/{id:int}", async (int id, PatchStudentRequest request, CupDatabase database, CancellationToken cancellationToken) =>
{
    var chosen = await database.ChooseSeasonAsync(request.Season, cancellationToken);
    await database.UpdateStudentAsync(id, chosen.Season, request.Grade, request.QualifiedEvents ?? new List<string>(), cancellationToken);
    return Results.Ok();
});

app.MapRazorPages();
app.Run();

public sealed record TabroomImportRequest(int TournamentId, IReadOnlyList<int>? EventIds = null);
public sealed record CreateTournamentRequest(string Name, DateOnly StartDate, string? State, string Kind);
public sealed record CreateEntryRequest(string EventKind, string EventName, int Place, string School, string Competitors, bool Prelim, int ElimWins, bool ReachedFinals, bool ReachedSemis, bool QualifiedToState);
public sealed record PatchTournamentRequest(string? Kind);
public sealed record PatchStudentRequest(int? Grade, List<string>? QualifiedEvents, int? Season = null);
