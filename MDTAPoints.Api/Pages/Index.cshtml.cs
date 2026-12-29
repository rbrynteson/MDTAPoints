using MDTAPoints.Api.Data;
using MDTAPoints.Api.Services;
using MDTAPoints.Core;
using Microsoft.AspNetCore.Mvc;
using Microsoft.AspNetCore.Mvc.RazorPages;

namespace MDTAPoints.Api.Pages;

public class IndexModel : PageModel
{
    private static readonly EventKind[] EventOrder =
    {
        EventKind.LincolnDouglas,
        EventKind.Classic,
        EventKind.PublicForum,
        EventKind.Policy,
        EventKind.Congress
    };

    private readonly CupDatabase _database;

    public IndexModel(CupDatabase database)
    {
        _database = database;
    }

    public EventKind Event { get; private set; } = EventKind.LincolnDouglas;
    public IReadOnlyList<IndividualStanding> Individuals { get; private set; } = Array.Empty<IndividualStanding>();
    public IReadOnlyList<TeamStanding> Teams { get; private set; } = Array.Empty<TeamStanding>();
    public string? Message { get; private set; }
    public int Season { get; private set; }
    public IReadOnlyList<int> Seasons { get; private set; } = Array.Empty<int>();

    public async Task OnGetAsync(string? @event, string? message, int? season)
    {
        Message = message;
        if (Enum.TryParse<EventKind>(@event, true, out var kind))
        {
            Event = kind;
        }

        await ChooseSeasonAsync(season);
        var standings = await LoadStandingsAsync();
        Individuals = standings.Individuals.Where(row => row.Event == Event).ToList();
        Teams = standings.Teams.Where(row => row.Event == Event).OrderBy(row => row.Rank).ToList();
    }

    public async Task<IActionResult> OnPostEditStudentAsync(int id, string displayName, int? grade, string? @event, int? season)
    {
        if (User.Identity?.IsAuthenticated != true)
        {
            return Challenge();
        }

        if (grade is < 2020 or > 2040)
        {
            return RedirectToPage(new { @event, season, message = "Enter a graduation year such as 2027, or leave it blank." });
        }

        var saved = await _database.UpdateStudentProfileAsync(id, displayName ?? "", grade, HttpContext.RequestAborted);
        return RedirectToPage(new
        {
            @event,
            season,
            message = saved ? "Student saved." : "Enter the student's name."
        });
    }

    public async Task<IActionResult> OnGetExportAsync(string? @event, string? table, int? season)
    {
        if (Enum.TryParse<EventKind>(@event, true, out var kind))
        {
            Event = kind;
        }

        var choice = table?.Trim().ToLowerInvariant();
        var all = choice == "all";
        if (choice is not ("individuals" or "teams" or "both" or "all"))
        {
            choice = "both";
            all = false;
        }

        await ChooseSeasonAsync(season);
        var standings = await LoadStandingsAsync();
        var individuals = all
            ? standings.Individuals.OrderBy(row => EventIndex(row.Event)).ToList()
            : standings.Individuals.Where(row => row.Event == Event).ToList();
        var teams = all
            ? standings.Teams.OrderBy(row => EventIndex(row.Event)).ThenBy(row => row.Rank).ToList()
            : standings.Teams.Where(row => row.Event == Event).OrderBy(row => row.Rank).ToList();
        var bytes = ExcelExports.Standings(
            individuals,
            teams,
            includeIndividuals: choice != "teams",
            includeTeams: choice != "individuals",
            includeEvent: all);
        var slug = ExcelExports.FileSlug(EventKindLabels.Display(Event));
        var fileName = choice switch
        {
            "all" => "mdta-cup-standings.xlsx",
            "individuals" => $"mdta-cup-{slug}-individuals.xlsx",
            "teams" => $"mdta-cup-{slug}-teams.xlsx",
            _ => $"mdta-cup-{slug}.xlsx"
        };
        return File(bytes, ExcelExports.ContentType, fileName);
    }

    private async Task<SeasonStandings> LoadStandingsAsync()
    {
        var standings = StandingsCalculator.Calculate(await _database.LoadSeasonAsync(Season, HttpContext.RequestAborted));
        return User.Identity?.IsAuthenticated == true
            ? standings
            : standings with { Individuals = standings.Individuals.Select(row => row.WithoutGraduationYear()).ToList() };
    }

    private async Task ChooseSeasonAsync(int? season)
    {
        var choice = await _database.ChooseSeasonAsync(season, HttpContext.RequestAborted);
        Season = choice.Season;
        Seasons = choice.Seasons;
    }

    private static int EventIndex(EventKind kind)
    {
        var index = Array.IndexOf(EventOrder, kind);
        return index < 0 ? int.MaxValue : index;
    }
}
