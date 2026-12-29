using MDTAPoints.Api.Data;
using MDTAPoints.Api.Services;
using MDTAPoints.Core;
using Microsoft.AspNetCore.Mvc;
using Microsoft.AspNetCore.Mvc.RazorPages;

namespace MDTAPoints.Api.Pages.Analytics;

public class IndexModel : PageModel
{
    private readonly CupDatabase _database;

    public IndexModel(CupDatabase database)
    {
        _database = database;
    }

    public ParticipationReport Report { get; private set; } = ParticipationAnalytics.Calculate(Array.Empty<ParticipationEntry>());
    public WeekendFieldReport Weekends { get; private set; } = WeekendFieldAnalytics.Calculate(Array.Empty<WeekendFieldEntry>());
    public bool AllDivisions { get; private set; }
    public int Season { get; private set; }
    public IReadOnlyList<int> Seasons { get; private set; } = Array.Empty<int>();
    public string ChartSvg => WeekendFieldChart.Render(Weekends);

    public async Task OnGetAsync(string? divisions, int? season)
    {
        await ChooseSeasonAsync(season);
        AllDivisions = IsAll(divisions);
        Report = ParticipationAnalytics.Calculate(await _database.LoadParticipationAsync(Season, AllDivisions, HttpContext.RequestAborted));
        Weekends = WeekendFieldAnalytics.Calculate(await _database.LoadWeekendFieldsAsync(Season, HttpContext.RequestAborted));
    }

    public async Task<IActionResult> OnGetExportAsync(string? divisions, int? season)
    {
        await ChooseSeasonAsync(season);
        var all = IsAll(divisions);
        var report = ParticipationAnalytics.Calculate(await _database.LoadParticipationAsync(Season, all, HttpContext.RequestAborted));
        var weekends = WeekendFieldAnalytics.Calculate(await _database.LoadWeekendFieldsAsync(Season, HttpContext.RequestAborted));
        var fileName = all ? "mdta-cup-analytics-all-divisions.xlsx" : "mdta-cup-analytics.xlsx";
        return File(ExcelExports.Analytics(report, weekends), ExcelExports.ContentType, fileName);
    }

    private async Task ChooseSeasonAsync(int? season)
    {
        var choice = await _database.ChooseSeasonAsync(season, HttpContext.RequestAborted);
        Season = choice.Season;
        Seasons = choice.Seasons;
    }

    private static bool IsAll(string? divisions) =>
        string.Equals(divisions, "all", StringComparison.OrdinalIgnoreCase);
}
