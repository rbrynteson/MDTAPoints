using System.Text.Encodings.Web;
using System.Text.Json;
using MDTAPoints.Api.Data;
using MDTAPoints.Api.Services;
using Microsoft.AspNetCore.Mvc;
using Microsoft.AspNetCore.Mvc.RazorPages;

namespace MDTAPoints.Api.Pages.Admin.Students;

public class IndexModel : PageModel
{
    private readonly CupDatabase _database;

    public IndexModel(CupDatabase database)
    {
        _database = database;
    }

    public IReadOnlyList<StudentAdminRow> Students { get; private set; } = Array.Empty<StudentAdminRow>();
    public IReadOnlyList<HeadToHeadRow> HeadToHead { get; private set; } = Array.Empty<HeadToHeadRow>();
    public string? Message { get; private set; }
    public string Search { get; private set; } = "";
    public int Season { get; private set; }
    public IReadOnlyList<int> Seasons { get; private set; } = Array.Empty<int>();
    public string StudentIndexJson { get; private set; } = "[]";

    public static int? GraduationYear(int? value) =>
        value is >= 2020 and <= 2040 ? value : null;

    public async Task OnGetAsync(string? message, string? q, int? season)
    {
        Message = message;
        Search = q ?? "";
        await LoadAsync(season);
    }

    public async Task<IActionResult> OnPostSaveAsync(int id, int? grade, string? q, int season)
    {
        var events = Request.Form["qualified"].ToArray().Select(value => value ?? "").Where(value => value.Length > 0).ToArray();
        await _database.UpdateStudentAsync(id, season, grade, events, HttpContext.RequestAborted);
        return RedirectToPage(new { message = "Student saved.", q, season });
    }

    public async Task<IActionResult> OnPostHeadToHeadAsync(int winnerId, int loserId, string? q, int season)
    {
        if (winnerId <= 0 || loserId <= 0)
        {
            Message = "Choose the winner and the loser from the search list.";
            Search = q ?? "";
            await LoadAsync(season);
            return Page();
        }

        if (winnerId == loserId)
        {
            Message = "A student cannot have a head-to-head result against themselves.";
            Search = q ?? "";
            await LoadAsync(season);
            return Page();
        }

        await _database.AddHeadToHeadAsync(season, winnerId, loserId, HttpContext.RequestAborted);
        return RedirectToPage(new { message = "Head-to-head result saved.", q, season });
    }

    public async Task<IActionResult> OnPostDeleteHeadToHeadAsync(int winnerId, int loserId, string? q, int season)
    {
        await _database.DeleteHeadToHeadAsync(season, winnerId, loserId, HttpContext.RequestAborted);
        return RedirectToPage(new { q, season });
    }

    public async Task<IActionResult> OnGetExportAsync(int? season)
    {
        await ChooseSeasonAsync(season);
        var students = await _database.ListStudentsAsync(Season, HttpContext.RequestAborted);
        var headToHead = await _database.ListHeadToHeadAsync(Season, HttpContext.RequestAborted);
        return File(ExcelExports.Students(students, headToHead), ExcelExports.ContentType, "mdta-students.xlsx");
    }

    private async Task ChooseSeasonAsync(int? season)
    {
        var choice = await _database.ChooseSeasonAsync(season, HttpContext.RequestAborted);
        Season = choice.Season;
        Seasons = choice.Seasons;
    }

    private async Task LoadAsync(int? season)
    {
        await ChooseSeasonAsync(season);
        Students = await _database.ListStudentsAsync(Season, HttpContext.RequestAborted);
        HeadToHead = await _database.ListHeadToHeadAsync(Season, HttpContext.RequestAborted);
        StudentIndexJson = JsonSerializer.Serialize(
            Students.Select(student => new
            {
                id = student.Id,
                name = student.DisplayName,
                school = student.SchoolName
            }),
            new JsonSerializerOptions { Encoder = JavaScriptEncoder.Default });
    }
}
