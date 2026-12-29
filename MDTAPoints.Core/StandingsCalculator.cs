using System.Globalization;

namespace MDTAPoints.Core;

public static class StandingsCalculator
{
    public const int TournamentsRequired = 4;

    public static SeasonStandings Calculate(SeasonInput input)
    {
        var qualified = input.Qualifications
            .Where(item => item.Qualified)
            .Select(item => (item.StudentId, item.Event))
            .ToHashSet();
        var headToHead = input.HeadToHead
            .Select(item => (item.WinnerStudentId, item.LoserStudentId))
            .ToHashSet();

        var individualApps = new List<Appearance>();
        var teamApps = new List<Appearance>();

        foreach (var entry in input.Entries)
        {
            var score = CupScorer.Score(new ScoreRequest(
                entry.TournamentKind,
                entry.Event,
                entry.VarsityOrOpen,
                entry.InState,
                entry.SchoolCount,
                entry.EntryCount,
                entry.BreaksToOctosOrDeeper,
                entry.HasFinalSession,
                entry.HasSemis,
                entry.Place,
                entry.ReachedElims,
                entry.ElimWins,
                entry.ReachedFinals,
                entry.ReachedSemis,
                entry.IsHouse));

            if (!score.Counts)
            {
                continue;
            }

            var detail = string.Join(", ", score.Reasons);
            if (EventKindLabels.IsTeamEvent(entry.Event))
            {
                teamApps.Add(Appearance.FromEntry(entry, "entry:" + entry.EntryId, score.Points, detail));
            }

            foreach (var competitor in entry.Competitors)
            {
                individualApps.Add(Appearance.FromCompetitor(entry, competitor, score.Points, detail));
                if (!EventKindLabels.IsTeamEvent(entry.Event))
                {
                    teamApps.Add(Appearance.FromCompetitor(entry, competitor, score.Points, detail));
                }
            }
        }

        var individuals = BuildIndividuals(individualApps, qualified, headToHead);
        var teams = BuildTeams(teamApps);
        return new SeasonStandings(individuals, teams);
    }

    private static List<IndividualStanding> BuildIndividuals(
        List<Appearance> apps,
        HashSet<(string StudentId, EventKind Event)> qualified,
        HashSet<(string Winner, string Loser)> headToHead)
    {
        var rows = new List<WorkingIndividual>();
        foreach (var group in apps.GroupBy(app => (app.StudentId, app.Event)))
        {
            var perTournament = group
                .GroupBy(app => app.TournamentId)
                .Select(tournament => tournament.OrderByDescending(app => app.Points).ThenBy(app => app.Place).First())
                .ToList();

            var kept = new List<Appearance>();
            var dropped = new List<Appearance>();
            foreach (var week in perTournament.GroupBy(app => app.Week))
            {
                var ordered = week
                    .OrderByDescending(app => app.Points)
                    .ThenBy(app => app.Place)
                    .ThenBy(app => app.TournamentId, StringComparer.Ordinal)
                    .ToList();
                kept.Add(ordered[0]);
                dropped.AddRange(ordered.Skip(1));
            }

            var latest = (kept.Count > 0 ? kept : perTournament).OrderByDescending(app => app.Start).First();
            var isQualified = qualified.Contains((group.Key.StudentId, group.Key.Event));
            var lines = kept.Concat(dropped)
                .OrderBy(app => app.Start)
                .ThenBy(app => app.TournamentName, StringComparer.OrdinalIgnoreCase)
                .Select(app => app.ToLine(dropped.Contains(app)))
                .ToList();
            if (isQualified)
            {
                lines.Add(new PointLine("", "State qualifier", latest.Start, 1, 0, false, "Qualified to state"));
            }

            rows.Add(new WorkingIndividual
            {
                StudentId = group.Key.StudentId,
                Name = latest.StudentName,
                SchoolId = latest.SchoolId,
                SchoolName = latest.SchoolName,
                Event = group.Key.Event,
                Points = kept.Sum(app => app.Points) + (isQualified ? 1 : 0),
                TournamentCount = kept.Select(app => app.TournamentId).Distinct().Count(),
                QualifiedToState = isQualified,
                Grade = GraduationYear(group.Select(app => app.Grade)),
                AveragePlace = AverageFinish(kept),
                Lines = lines
            });
        }

        var orderedRows = rows
            .OrderByDescending(row => row.Points)
            .ThenByDescending(row => row.QualifiedToState)
            .ThenBy(row => row.Grade ?? int.MaxValue)
            .ThenByDescending(row => row.TournamentCount >= TournamentsRequired)
            .ThenBy(row => row.Event)
            .ThenBy(row => row.Name, StringComparer.OrdinalIgnoreCase)
            .ToList();

        orderedRows = ApplyIndividualTieBreak(orderedRows, headToHead);

        foreach (var eventRows in orderedRows.GroupBy(row => row.Event))
        {
            var awardOrder = eventRows.Where(row => row.TournamentCount >= TournamentsRequired).ToList();
            for (var index = 0; index < awardOrder.Count; index++)
            {
                var tiedWithPrevious = index > 0 && FullyTied(
                    awardOrder[index - 1],
                    awardOrder[index],
                    TieSize(awardOrder, awardOrder[index]),
                    headToHead);
                awardOrder[index].AwardRank = tiedWithPrevious ? awardOrder[index - 1].AwardRank : index + 1;
            }

            ApplyAwardNotes(awardOrder, headToHead);
        }

        return orderedRows.Select(row => row.ToStanding()).ToList();
    }

    private static List<WorkingIndividual> ApplyIndividualTieBreak(
        List<WorkingIndividual> rows,
        HashSet<(string Winner, string Loser)> headToHead)
    {
        var result = new List<WorkingIndividual>();
        var index = 0;
        while (index < rows.Count)
        {
            var end = index + 1;
            while (end < rows.Count && SamePrimaryKey(rows[index], rows[end]))
            {
                end++;
            }

            var group = rows.Skip(index).Take(end - index).ToList();
            group.Sort((left, right) => CompareRest(left, right, group.Count, headToHead));
            result.AddRange(group);
            index = end;
        }

        return result;
    }

    // Only students competing for the same award are tied, so another event or an ineligible student never changes the size of the tie.
    private static bool SamePrimaryKey(WorkingIndividual left, WorkingIndividual right) =>
        left.Event == right.Event
        && (left.TournamentCount >= TournamentsRequired) == (right.TournamentCount >= TournamentsRequired)
        && left.Points == right.Points
        && left.QualifiedToState == right.QualifiedToState
        && left.Grade == right.Grade;

    private static int TieSize(IReadOnlyList<WorkingIndividual> rows, WorkingIndividual row) =>
        rows.Count(item => SamePrimaryKey(item, row));

    // Negative when left won, positive when right won, and zero when head-to-head does not decide the tie.
    private static int CompareHeadToHead(
        WorkingIndividual left,
        WorkingIndividual right,
        int groupSize,
        HashSet<(string Winner, string Loser)> headToHead)
    {
        if (groupSize != 2)
        {
            return 0;
        }

        var leftWon = headToHead.Contains((left.StudentId, right.StudentId));
        var rightWon = headToHead.Contains((right.StudentId, left.StudentId));
        return leftWon == rightWon ? 0 : leftWon ? -1 : 1;
    }

    private static int CompareRest(
        WorkingIndividual left,
        WorkingIndividual right,
        int groupSize,
        HashSet<(string Winner, string Loser)> headToHead)
    {
        var decided = CompareHeadToHead(left, right, groupSize, headToHead);
        return decided != 0 ? decided : CompareAward(left, right);
    }

    private static void ApplyAwardNotes(
        List<WorkingIndividual> awardOrder,
        HashSet<(string Winner, string Loser)> headToHead)
    {
        var index = 0;
        while (index < awardOrder.Count)
        {
            var end = index + 1;
            while (end < awardOrder.Count && awardOrder[end].Points == awardOrder[index].Points)
            {
                end++;
            }

            if (end - index > 1)
            {
                var group = awardOrder.GetRange(index, end - index);
                var clusterStart = 0;
                while (clusterStart < group.Count)
                {
                    var clusterEnd = clusterStart + 1;
                    while (clusterEnd < group.Count && group[clusterEnd].AwardRank == group[clusterStart].AwardRank)
                    {
                        clusterEnd++;
                    }

                    var note = ClusterNote(group, clusterStart, clusterEnd, headToHead);
                    for (var groupIndex = clusterStart; groupIndex < clusterEnd; groupIndex++)
                    {
                        group[groupIndex].AwardNote = note;
                    }

                    clusterStart = clusterEnd;
                }
            }

            index = end;
        }
    }

    private static string ClusterNote(
        IReadOnlyList<WorkingIndividual> group,
        int start,
        int end,
        HashSet<(string Winner, string Loser)> headToHead)
    {
        var row = group[start];
        var compared = start > 0 ? group[start - 1] : end < group.Count ? group[end] : null;
        return compared is null ? AveragePlaceNote(row) : Difference(row, compared, group, headToHead);
    }

    private static string Difference(
        WorkingIndividual row,
        WorkingIndividual other,
        IReadOnlyList<WorkingIndividual> group,
        HashSet<(string Winner, string Loser)> headToHead)
    {
        if (row.QualifiedToState != other.QualifiedToState)
        {
            return row.QualifiedToState ? "State qualifier" : "No state qualification";
        }

        if (row.Grade != other.Grade)
        {
            return row.Grade is int year ? IndividualStanding.ClassNote + year : IndividualStanding.NoGraduationYearNote;
        }

        var decided = CompareHeadToHead(row, other, TieSize(group, row), headToHead);
        if (decided != 0)
        {
            return decided < 0 ? "Won head-to-head" : "Lost head-to-head";
        }

        if (row.TournamentCount != other.TournamentCount)
        {
            return row.TournamentCount + " in-state tournaments";
        }

        return AveragePlaceNote(row);
    }

    private static int? GraduationYear(IEnumerable<int?> values)
    {
        var years = values.Where(value => value is >= 2020 and <= 2040).Select(value => value!.Value).ToList();
        return years.Count == 0 ? null : years.Min();
    }

    private static double AverageFinish(IReadOnlyList<Appearance> kept)
    {
        if (kept.Count == 0)
        {
            return 0;
        }

        var sum = 0;
        foreach (var appearance in kept)
        {
            sum += appearance.Place;
        }

        return Math.Round(sum / (double)kept.Count, 3, MidpointRounding.AwayFromZero);
    }

    private static string AveragePlaceNote(WorkingIndividual row) =>
        "Average place " + row.AveragePlace.ToString("0.###", CultureInfo.InvariantCulture);

    private static bool FullyTied(
        WorkingIndividual left,
        WorkingIndividual right,
        int groupSize,
        HashSet<(string Winner, string Loser)> headToHead) =>
        left.Points == right.Points
        && left.QualifiedToState == right.QualifiedToState
        && left.Grade == right.Grade
        && left.TournamentCount == right.TournamentCount
        && Math.Abs(left.AveragePlace - right.AveragePlace) < 0.0001
        && CompareHeadToHead(left, right, groupSize, headToHead) == 0;

    private static int CompareAward(WorkingIndividual left, WorkingIndividual right)
    {
        var tournaments = right.TournamentCount.CompareTo(left.TournamentCount);
        if (tournaments != 0)
        {
            return tournaments;
        }

        var place = left.AveragePlace.CompareTo(right.AveragePlace);
        if (place != 0)
        {
            return place;
        }

        return string.Compare(left.Name, right.Name, StringComparison.OrdinalIgnoreCase);
    }

    private static List<TeamStanding> BuildTeams(List<Appearance> apps)
    {
        var rows = new List<WorkingTeam>();
        foreach (var schoolEvent in apps.GroupBy(app => (app.SchoolId, app.Event)))
        {
            var keptLines = new List<PointLine>();
            var droppedLines = new List<PointLine>();
            var places = new List<int>();
            var points = 0;
            var tournaments = 0;

            foreach (var week in schoolEvent.GroupBy(app => app.Week))
            {
                var choices = week.GroupBy(app => app.TournamentId).Select(tournament =>
                {
                    var top = tournament.OrderByDescending(app => app.Points).ThenBy(app => app.Place).Take(2).ToList();
                    return new TournamentChoice(tournament.First(), top, top.Sum(app => app.Points));
                }).OrderByDescending(choice => choice.Sum).ThenBy(choice => choice.Top.Min(app => app.Place)).ToList();

                if (choices.Count == 0)
                {
                    continue;
                }

                points += choices[0].Sum;
                tournaments++;
                places.AddRange(choices[0].Top.Select(app => app.Place));
                keptLines.Add(choices[0].Source.ToLine(false, choices[0].Sum, "Top 2"));
                droppedLines.AddRange(choices.Skip(1).Select(choice => choice.Source.ToLine(true, choice.Sum, "Another tournament this week")));
            }

            var latest = schoolEvent.OrderByDescending(app => app.Start).First();
            rows.Add(new WorkingTeam
            {
                SchoolId = schoolEvent.Key.SchoolId,
                SchoolName = latest.SchoolName,
                Event = schoolEvent.Key.Event,
                Points = points,
                TournamentCount = tournaments,
                AveragePlace = places.Count == 0 ? 0 : places.Average(),
                Lines = keptLines.Concat(droppedLines).OrderBy(line => line.Start).ToList()
            });
        }

        return RankTeams(rows).Select(row => row.ToStanding()).ToList();
    }

    private static List<WorkingTeam> RankTeams(List<WorkingTeam> rows) =>
        rows.GroupBy(row => row.Event).SelectMany(group => RankEvent(group.ToList())).ToList();

    private static List<WorkingTeam> RankEvent(List<WorkingTeam> rows)
    {
        var ordered = rows
            .OrderByDescending(row => row.Points)
            .ThenByDescending(row => row.TournamentCount)
            .ThenBy(row => row.AveragePlace)
            .ThenBy(row => row.SchoolName, StringComparer.OrdinalIgnoreCase)
            .ToList();
        var ranks = CompetitionRanks(ordered, (left, right) =>
        {
            var points = right.Points.CompareTo(left.Points);
            if (points != 0)
            {
                return points;
            }

            var tournaments = right.TournamentCount.CompareTo(left.TournamentCount);
            if (tournaments != 0)
            {
                return tournaments;
            }

            return left.AveragePlace.CompareTo(right.AveragePlace);
        });
        for (var index = 0; index < ordered.Count; index++)
        {
            ordered[index].Rank = ranks[index];
        }

        return ordered;
    }

    private static List<int> CompetitionRanks<T>(IReadOnlyList<T> ordered, Comparison<T> compare)
    {
        var ranks = new List<int>(ordered.Count);
        for (var index = 0; index < ordered.Count; index++)
        {
            if (index == 0 || compare(ordered[index - 1], ordered[index]) != 0)
            {
                ranks.Add(index + 1);
            }
            else
            {
                ranks.Add(ranks[^1]);
            }
        }

        return ranks;
    }

    private sealed class Appearance
    {
        public string TournamentId { get; init; } = "";
        public string TournamentName { get; init; } = "";
        public DateOnly Start { get; init; }
        public string Week { get; init; } = "";
        public EventKind Event { get; init; }
        public string SchoolId { get; init; } = "";
        public string SchoolName { get; init; } = "";
        public string StudentId { get; init; } = "";
        public string StudentName { get; init; } = "";
        public int? Grade { get; init; }
        public int Points { get; init; }
        public int Place { get; init; }
        public string Detail { get; init; } = "";

        public PointLine ToLine(bool dropped) =>
            new(TournamentId, TournamentName, Start, Points, Place, dropped, Detail);

        public PointLine ToLine(bool dropped, int points, string detail) =>
            new(TournamentId, TournamentName, Start, points, Place, dropped, detail);

        public static Appearance FromEntry(SeasonEntry entry, string unitId, int points, string detail) => new()
        {
            TournamentId = entry.TournamentId,
            TournamentName = entry.TournamentName,
            Start = entry.StartDate,
            Week = SeasonWeek.Key(entry.StartDate),
            Event = entry.Event,
            SchoolId = entry.SchoolId,
            SchoolName = entry.SchoolName,
            StudentId = unitId,
            StudentName = entry.SchoolName,
            Points = points,
            Place = entry.Place,
            Detail = detail
        };

        public static Appearance FromCompetitor(SeasonEntry entry, SeasonCompetitor competitor, int points, string detail) => new()
        {
            TournamentId = entry.TournamentId,
            TournamentName = entry.TournamentName,
            Start = entry.StartDate,
            Week = SeasonWeek.Key(entry.StartDate),
            Event = entry.Event,
            SchoolId = competitor.SchoolId,
            SchoolName = competitor.SchoolName,
            StudentId = competitor.StudentId,
            StudentName = competitor.Name,
            Grade = competitor.Grade,
            Points = points,
            Place = entry.Place,
            Detail = detail
        };
    }

    private sealed record TournamentChoice(Appearance Source, List<Appearance> Top, int Sum);

    private sealed class WorkingIndividual
    {
        public string StudentId { get; set; } = "";
        public string Name { get; set; } = "";
        public string SchoolId { get; set; } = "";
        public string SchoolName { get; set; } = "";
        public EventKind Event { get; set; }
        public int Points { get; set; }
        public int TournamentCount { get; set; }
        public bool QualifiedToState { get; set; }
        public int? Grade { get; set; }
        public double AveragePlace { get; set; }
        public int? AwardRank { get; set; }
        public string? AwardNote { get; set; }
        public List<PointLine> Lines { get; set; } = new();

        public IndividualStanding ToStanding() => new(
            StudentId,
            Name,
            SchoolId,
            SchoolName,
            Event,
            Points,
            TournamentCount >= TournamentsRequired,
            TournamentCount,
            QualifiedToState,
            Grade,
            AveragePlace,
            AwardRank,
            Lines,
            AwardNote);
    }

    private sealed class WorkingTeam
    {
        public string SchoolId { get; set; } = "";
        public string SchoolName { get; set; } = "";
        public EventKind Event { get; set; }
        public int Points { get; set; }
        public int Rank { get; set; }
        public int TournamentCount { get; set; }
        public double AveragePlace { get; set; }
        public List<PointLine> Lines { get; set; } = new();

        public TeamStanding ToStanding() => new(
            SchoolId,
            SchoolName,
            Event,
            Points,
            Rank,
            TournamentCount,
            AveragePlace,
            Lines);
    }
}
