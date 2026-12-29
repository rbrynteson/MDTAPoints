using System.Globalization;

namespace MDTAPoints.Core;

public static class SeasonWeek
{
    public static string Key(DateOnly date)
    {
        var day = date.ToDateTime(TimeOnly.MinValue);
        return $"{ISOWeek.GetYear(day)}-W{ISOWeek.GetWeekOfYear(day):00}";
    }
}

/// <summary>A season runs July 1 through June 30 and is identified by the year it starts in.</summary>
public static class CupSeason
{
    public static int For(DateOnly date) => date.Month >= 7 ? date.Year : date.Year - 1;

    public static DateOnly Start(int season) => new(season, 7, 1);

    public static DateOnly End(int season) => new(season + 1, 6, 30);

    public static string Label(int season) => $"{season}-{(season + 1) % 100:00}";

    /// <summary>Uses the requested season, then the one in progress, then the latest one with published results.</summary>
    public static int Choose(int? requested, IReadOnlyCollection<int> published, DateOnly today)
    {
        if (requested is >= 2000 and <= 2100)
        {
            return requested.Value;
        }

        var current = For(today);
        return published.Count == 0 || published.Contains(current) ? current : published.Max();
    }
}

public sealed record SeasonCompetitor(string StudentId, string Name, string SchoolId, string SchoolName, int? Grade);

public sealed record SeasonEntry(
    string TournamentId,
    string TournamentName,
    DateOnly StartDate,
    bool InState,
    TournamentKind TournamentKind,
    EventKind Event,
    bool VarsityOrOpen,
    int SchoolCount,
    int EntryCount,
    bool BreaksToOctosOrDeeper,
    bool HasFinalSession,
    bool HasSemis,
    bool IsHouse,
    string EntryId,
    string SchoolId,
    string SchoolName,
    int Place,
    bool ReachedElims,
    int ElimWins,
    bool ReachedFinals,
    bool ReachedSemis,
    IReadOnlyList<SeasonCompetitor> Competitors);

public sealed record ManualQualification(string StudentId, EventKind Event, bool Qualified);

public sealed record HeadToHeadResult(string WinnerStudentId, string LoserStudentId);

public sealed record SeasonInput(
    IReadOnlyList<SeasonEntry> Entries,
    IReadOnlyList<ManualQualification> Qualifications,
    IReadOnlyList<HeadToHeadResult> HeadToHead);

public sealed record PointLine(
    string TournamentId,
    string TournamentName,
    DateOnly Start,
    int Points,
    int Place,
    bool Dropped,
    string Detail);

public sealed record IndividualStanding(
    string StudentId,
    string Name,
    string SchoolId,
    string SchoolName,
    EventKind Event,
    int Points,
    bool Eligible,
    int TournamentCount,
    bool QualifiedToState,
    int? Grade,
    double AveragePlace,
    int? AwardRank,
    IReadOnlyList<PointLine> Lines,
    string? AwardNote = null)
{
    public const string ClassNote = "Class of ";
    public const string NoGraduationYearNote = "Graduation year not recorded";

    /// <summary>The standing shown to visitors who are not signed in. It says graduation year decided a tie without giving the year.</summary>
    public IndividualStanding WithoutGraduationYear() => this with
    {
        Grade = null,
        AwardNote = AwardNote is not null && (AwardNote.StartsWith(ClassNote, StringComparison.Ordinal) || AwardNote == NoGraduationYearNote)
            ? "Graduation year"
            : AwardNote
    };
}

public sealed record TeamStanding(
    string SchoolId,
    string SchoolName,
    EventKind Event,
    int Points,
    int Rank,
    int TournamentCount,
    double AveragePlace,
    IReadOnlyList<PointLine> Lines);

public sealed record SeasonStandings(
    IReadOnlyList<IndividualStanding> Individuals,
    IReadOnlyList<TeamStanding> Teams);
