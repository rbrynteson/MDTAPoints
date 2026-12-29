using MDTAPoints.Core;

namespace MDTAPoints.Tests;

public class StandingsCalculatorTests
{
    [Fact]
    public void A_student_keeps_the_higher_tournament_in_the_same_week()
    {
        var standings = StandingsCalculator.Calculate(new SeasonInput(
            new[]
            {
                DebateEntry("a", new DateOnly(2026, 10, 10), "Ada", "edina", place: 1, pointsHint: 0),
                DebateEntry("b", new DateOnly(2026, 10, 11), "Ada", "edina", place: 20, pointsHint: 0)
            },
            Array.Empty<ManualQualification>(),
            Array.Empty<HeadToHeadResult>()));

        var ada = standings.Individuals.Single();
        Assert.Equal(4, ada.Points);
        Assert.Contains(ada.Lines, line => line.Dropped && line.TournamentId == "b");
        Assert.False(ada.Eligible);
    }

    [Fact]
    public void Four_in_state_invitationals_and_a_state_qualifier_make_the_award_total()
    {
        var entries = Enumerable.Range(1, 4)
            .Select(week => DebateEntry("t" + week, new DateOnly(2026, 9, 5).AddDays(7 * week), "Ada", "edina", place: 13))
            .ToList();
        var standings = StandingsCalculator.Calculate(new SeasonInput(
            entries,
            new[] { new ManualQualification("ada", EventKind.LincolnDouglas, true) },
            Array.Empty<HeadToHeadResult>()));

        var ada = standings.Individuals.Single();
        Assert.Equal(5, ada.Points);
        Assert.True(ada.Eligible);
        Assert.Equal(1, ada.AwardRank);
        Assert.True(ada.QualifiedToState);
    }

    [Fact]
    public void An_in_state_nsda_congress_result_counts_toward_the_four_tournament_minimum()
    {
        var entries = Enumerable.Range(1, 3)
            .Select(week => CongressEntry("t" + week, new DateOnly(2026, 9, 5).AddDays(7 * week), TournamentKind.Invitational))
            .Append(CongressEntry("nsda", new DateOnly(2026, 11, 7), TournamentKind.NsdaQualifier))
            .ToList();

        var ada = StandingsCalculator.Calculate(new SeasonInput(entries, Array.Empty<ManualQualification>(), Array.Empty<HeadToHeadResult>()))
            .Individuals.Single();

        Assert.True(ada.Eligible);
        Assert.Equal(4, ada.TournamentCount);
    }

    [Fact]
    public void Tie_breaks_follow_state_qualification_grade_head_to_head_then_schedule()
    {
        var entries = new List<SeasonEntry>
        {
            DebateEntry("t1", new DateOnly(2026, 9, 12), "Senior", "edina", place: 13, studentId: "senior", grade: 2027),
            DebateEntry("t1", new DateOnly(2026, 9, 12), "Junior", "eden prairie", place: 13, studentId: "junior", grade: 2028),
            DebateEntry("t2", new DateOnly(2026, 9, 19), "Qualified", "minnetonka", place: 13, studentId: "qualified", grade: 2029),
            DebateEntry("t2", new DateOnly(2026, 9, 19), "Plain", "chanhassen", place: 13, studentId: "plain", grade: 2029)
        };
        for (var week = 3; week <= 4; week++)
        {
            var date = new DateOnly(2026, 9, 5).AddDays(7 * week);
            entries.Add(DebateEntry("w" + week, date, "Senior", "edina", place: 13, studentId: "senior", grade: 2027));
            entries.Add(DebateEntry("w" + week, date, "Junior", "eden prairie", place: 13, studentId: "junior", grade: 2028));
            entries.Add(DebateEntry("w" + week, date, "Qualified", "minnetonka", place: 13, studentId: "qualified", grade: 2029));
            entries.Add(DebateEntry("w" + week, date, "Plain", "chanhassen", place: 13, studentId: "plain", grade: 2029));
        }

        var rows = StandingsCalculator.Calculate(new SeasonInput(
            entries,
            new[] { new ManualQualification("qualified", EventKind.LincolnDouglas, true) },
            Array.Empty<HeadToHeadResult>())).Individuals;

        Assert.Equal(new[] { "Qualified", "Senior", "Junior", "Plain" }, rows.Select(row => row.Name).ToArray());
    }

    [Fact]
    public void Head_to_head_applies_only_to_a_two_person_tie()
    {
        var entries = new List<SeasonEntry>();
        foreach (var student in new[] { ("ada", "Ada"), ("bea", "Bea"), ("cy", "Cy") })
        {
            for (var week = 1; week <= 4; week++)
            {
                entries.Add(DebateEntry("t" + week, new DateOnly(2026, 9, 5).AddDays(7 * week), student.Item2, "edina", place: 13, studentId: student.Item1, grade: 2027));
            }
        }

        var withHeadToHead = StandingsCalculator.Calculate(new SeasonInput(
            entries.Where(entry => entry.Competitors[0].StudentId != "cy").ToList(),
            Array.Empty<ManualQualification>(),
            new[] { new HeadToHeadResult("bea", "ada") })).Individuals;
        var threeWay = StandingsCalculator.Calculate(new SeasonInput(
            entries,
            Array.Empty<ManualQualification>(),
            new[] { new HeadToHeadResult("bea", "ada") })).Individuals;

        Assert.Equal(new[] { "Bea", "Ada" }, withHeadToHead.Select(row => row.Name).ToArray());
        Assert.Equal(new[] { "Ada", "Bea", "Cy" }, threeWay.Select(row => row.Name).ToArray());
        Assert.Equal("Average place 13", threeWay.Single(row => row.Name == "Ada").AwardNote);
        Assert.Equal("Won head-to-head", withHeadToHead.Single(row => row.Name == "Bea").AwardNote);
        Assert.Equal("Lost head-to-head", withHeadToHead.Single(row => row.Name == "Ada").AwardNote);
    }

    private static IEnumerable<SeasonEntry> Weeks(string name, int count = 4, EventKind kind = EventKind.LincolnDouglas, int place = 13) =>
        Enumerable.Range(1, count).Select(week => DebateEntry(
            "t" + week,
            new DateOnly(2026, 9, 5).AddDays(7 * week),
            name,
            "edina",
            place: place,
            studentId: name.ToLowerInvariant(),
            grade: 2027) with { Event = kind });

    private static IReadOnlyList<IndividualStanding> Rank(IEnumerable<SeasonEntry> entries, params HeadToHeadResult[] results) =>
        StandingsCalculator.Calculate(new SeasonInput(entries.ToList(), Array.Empty<ManualQualification>(), results)).Individuals;

    [Fact]
    public void Head_to_head_ignores_students_in_other_events_and_ineligible_students()
    {
        var pair = Weeks("Ada").Concat(Weeks("Bea"));
        var otherEvent = Rank(pair.Concat(Weeks("Zed", kind: EventKind.Policy)), new HeadToHeadResult("bea", "ada"));
        // Cy reaches the same 4 points in one tournament, so Cy is not eligible for the award.
        var ineligible = Rank(pair.Concat(Weeks("Cy", count: 1, place: 1)), new HeadToHeadResult("bea", "ada"));

        Assert.All(new[] { otherEvent, ineligible }, rows =>
        {
            Assert.Equal(1, rows.Single(row => row.Name == "Bea").AwardRank);
            Assert.Equal("Won head-to-head", rows.Single(row => row.Name == "Bea").AwardNote);
            Assert.Equal(2, rows.Single(row => row.Name == "Ada").AwardRank);
            Assert.Equal("Lost head-to-head", rows.Single(row => row.Name == "Ada").AwardNote);
        });
        Assert.Equal(4, ineligible.Single(row => row.Name == "Cy").Points);
        Assert.Null(ineligible.Single(row => row.Name == "Cy").AwardRank);
    }

    [Fact]
    public void Three_identical_students_share_first_even_with_a_head_to_head_result()
    {
        var rows = Rank(Weeks("Ada").Concat(Weeks("Bea")).Concat(Weeks("Cy")), new HeadToHeadResult("bea", "ada"));

        Assert.All(rows, row => Assert.Equal(1, row.AwardRank));
    }

    [Fact]
    public void A_split_head_to_head_does_not_decide_the_tie()
    {
        var rows = Rank(Weeks("Ada").Concat(Weeks("Bea")), new HeadToHeadResult("bea", "ada"), new HeadToHeadResult("ada", "bea"));

        Assert.All(rows, row => Assert.Equal(1, row.AwardRank));
        Assert.All(rows, row => Assert.Equal("Average place 13", row.AwardNote));
    }

    [Fact]
    public void Same_points_show_the_average_place_that_separates_the_award()
    {
        var entries = new List<SeasonEntry>();
        foreach (var student in new[] { ("buhr", "Buhr", 2), ("brown", "Brown", 6), ("deleon", "DeLeon", 6) })
        {
            for (var week = 1; week <= 4; week++)
            {
                entries.Add(DebateEntry(
                    "t" + week,
                    new DateOnly(2026, 9, 5).AddDays(7 * week),
                    student.Item2,
                    "school",
                    place: student.Item3,
                    studentId: student.Item1));
            }
        }

        var rows = StandingsCalculator.Calculate(new SeasonInput(
            entries,
            Array.Empty<ManualQualification>(),
            Array.Empty<HeadToHeadResult>())).Individuals;

        Assert.Equal(1, rows.Single(row => row.Name == "Buhr").AwardRank);
        Assert.Equal(2, rows.Single(row => row.Name == "Brown").AwardRank);
        Assert.Equal(2, rows.Single(row => row.Name == "DeLeon").AwardRank);
        Assert.Equal("Average place 2", rows.Single(row => row.Name == "Buhr").AwardNote);
        Assert.Equal("Average place 6", rows.Single(row => row.Name == "Brown").AwardNote);
        Assert.Equal("Average place 6", rows.Single(row => row.Name == "DeLeon").AwardNote);
        Assert.Equal(rows.Single(row => row.Name == "Brown").AveragePlace, rows.Single(row => row.Name == "DeLeon").AveragePlace);
    }

    [Fact]
    public void Partners_with_the_same_finishes_show_the_same_average_and_tie_note()
    {
        var entries = new List<SeasonEntry>();
        for (var week = 1; week <= 4; week++)
        {
            var date = new DateOnly(2026, 9, 5).AddDays(7 * week);
            entries.Add(DebateEntry("t" + week, date, "Leader", "edina", place: 1, studentId: "leader"));
        }

        for (var week = 1; week <= 8; week++)
        {
            var date = new DateOnly(2026, 9, 5).AddDays(7 * week);
            entries.Add(DebateEntry("m" + week, date, "Many", "school", place: 20, studentId: "many"));
            entries.Add(DebateEntry("p" + week, date, "Hoeschen", "mounds", place: week % 2 == 0 ? 2 : 4, studentId: "hoeschen"));
            entries.Add(DebateEntry("p" + week, date, "Kim", "mounds", place: week % 2 == 0 ? 2 : 4, studentId: "kim"));
        }

        var rows = StandingsCalculator.Calculate(new SeasonInput(
            entries,
            Array.Empty<ManualQualification>(),
            Array.Empty<HeadToHeadResult>())).Individuals;
        var hoeschen = rows.Single(row => row.Name == "Hoeschen");
        var kim = rows.Single(row => row.Name == "Kim");

        Assert.Equal(hoeschen.Points, kim.Points);
        Assert.Equal(hoeschen.AveragePlace, kim.AveragePlace);
        Assert.Equal(hoeschen.AwardNote, kim.AwardNote);
        Assert.Equal(3, hoeschen.AveragePlace);
    }

    [Fact]
    public void A_tied_partnership_does_not_get_two_different_tie_notes()
    {
        var entries = new List<SeasonEntry>();
        for (var week = 1; week <= 8; week++)
        {
            var date = new DateOnly(2026, 9, 5).AddDays(7 * week);
            entries.Add(DebateEntry("many" + week, date, "Many", "edina", place: 20, studentId: "many"));
        }

        for (var week = 1; week <= 4; week++)
        {
            var date = new DateOnly(2026, 11, 1).AddDays(7 * week);
            entries.Add(DebateEntry("pair" + week, date, "Bora", "eastview", place: 7, studentId: "bora"));
            entries.Add(DebateEntry("pair" + week, date, "Vengal", "eastview", place: 7, studentId: "vengal"));
            entries.Add(DebateEntry("later" + week, date, "Later", "school", place: 12, studentId: "later"));
        }

        var rows = StandingsCalculator.Calculate(new SeasonInput(
            entries,
            Array.Empty<ManualQualification>(),
            Array.Empty<HeadToHeadResult>())).Individuals;
        var bora = rows.Single(row => row.Name == "Bora");
        var vengal = rows.Single(row => row.Name == "Vengal");

        Assert.Equal(bora.Points, vengal.Points);
        Assert.Equal(bora.AwardRank, vengal.AwardRank);
        Assert.Equal(bora.AwardNote, vengal.AwardNote);
        Assert.Equal("4 in-state tournaments", bora.AwardNote);
    }

    [Fact]
    public void A_student_with_a_unique_point_total_has_no_tie_note()
    {
        var entries = new List<SeasonEntry>();
        for (var week = 1; week <= 4; week++)
        {
            var date = new DateOnly(2026, 9, 5).AddDays(7 * week);
            entries.Add(DebateEntry("t" + week, date, "Ada", "edina", place: 1, studentId: "ada"));
            entries.Add(DebateEntry("t" + week, date, "Bea", "edina", place: 8, studentId: "bea"));
        }

        var rows = StandingsCalculator.Calculate(new SeasonInput(
            entries,
            Array.Empty<ManualQualification>(),
            Array.Empty<HeadToHeadResult>())).Individuals;

        Assert.All(rows, row => Assert.Null(row.AwardNote));
    }

    [Fact]
    public void Grade_is_shown_when_it_separates_students_with_the_same_points()
    {
        var entries = new List<SeasonEntry>();
        for (var week = 1; week <= 4; week++)
        {
            var date = new DateOnly(2026, 9, 5).AddDays(7 * week);
            entries.Add(DebateEntry("t" + week, date, "Senior", "edina", place: 6, studentId: "senior", grade: 2027));
            entries.Add(DebateEntry("t" + week, date, "Junior", "edina", place: 6, studentId: "junior", grade: 2028));
        }

        var rows = StandingsCalculator.Calculate(new SeasonInput(
            entries,
            Array.Empty<ManualQualification>(),
            Array.Empty<HeadToHeadResult>())).Individuals;

        Assert.Equal("Class of 2027", rows.Single(row => row.Name == "Senior").AwardNote);
        Assert.Equal("Class of 2028", rows.Single(row => row.Name == "Junior").AwardNote);

        var shownToVisitors = rows.Select(row => row.WithoutGraduationYear()).ToList();
        Assert.All(shownToVisitors, row => Assert.Null(row.Grade));
        Assert.All(shownToVisitors, row => Assert.Equal("Graduation year", row.AwardNote));
    }

    [Fact]
    public void Team_points_count_a_partnership_once_and_keep_one_tournament_per_week()
    {
        var weekend = new DateOnly(2026, 10, 10);
        var standings = StandingsCalculator.Calculate(new SeasonInput(
            new[]
            {
                Partnership("a", weekend, "entry-1", 1, "ada", "bea"),
                Partnership("a", weekend, "entry-2", 6, "cy", "dee"),
                Partnership("a", weekend, "entry-3", 20, "ev", "fay"),
                Partnership("b", weekend.AddDays(1), "entry-4", 1, "ada", "bea")
            },
            Array.Empty<ManualQualification>(),
            Array.Empty<HeadToHeadResult>()));

        var school = standings.Teams.Single(team => team.Event == EventKind.PublicForum);
        Assert.Equal(7, school.Points);
        Assert.Contains(school.Lines, line => line.Dropped);
        Assert.Equal(4, standings.Individuals.Single(row => row.Name == "ada").Points);
        Assert.Equal(3, standings.Individuals.Single(row => row.Name == "cy").Points);
    }

    [Fact]
    public void Award_places_restart_for_each_event()
    {
        var entries = new List<SeasonEntry>();
        foreach (var student in new[]
        {
            ("ada", "Ada", EventKind.LincolnDouglas, 1),
            ("bea", "Bea", EventKind.LincolnDouglas, 13),
            ("cy", "Cy", EventKind.Policy, 1)
        })
        {
            for (var week = 1; week <= 4; week++)
            {
                entries.Add(DebateEntry(
                    "t" + week,
                    new DateOnly(2026, 9, 5).AddDays(7 * week),
                    student.Item2,
                    "edina",
                    place: student.Item4,
                    studentId: student.Item1) with { Event = student.Item3 });
            }
        }

        var rows = StandingsCalculator.Calculate(new SeasonInput(
            entries,
            Array.Empty<ManualQualification>(),
            Array.Empty<HeadToHeadResult>())).Individuals;

        Assert.Equal(1, rows.Single(row => row.Name == "Ada").AwardRank);
        Assert.Equal(2, rows.Single(row => row.Name == "Bea").AwardRank);
        Assert.Equal(1, rows.Single(row => row.Name == "Cy").AwardRank);
    }

    [Fact]
    public void Each_event_keeps_its_own_team_winner()
    {
        var entries = new List<SeasonEntry>
        {
            DebateEntry("ld", new DateOnly(2026, 10, 10), "A One", "alpha", place: 1, schoolId: "alpha"),
            DebateEntry("ld", new DateOnly(2026, 10, 10), "C One", "charlie", place: 2, schoolId: "charlie"),
            DebateEntry("ld", new DateOnly(2026, 10, 10), "B One", "bravo", place: 6, schoolId: "bravo"),
            Partnership("pf", new DateOnly(2026, 10, 17), "alpha-pf", 1, "A Two", "A Three", schoolId: "alpha"),
            Partnership("pf", new DateOnly(2026, 10, 17), "bravo-pf", 6, "B Two", "B Three", schoolId: "bravo")
        };

        var standings = StandingsCalculator.Calculate(new SeasonInput(entries, Array.Empty<ManualQualification>(), Array.Empty<HeadToHeadResult>()));
        var ld = standings.Teams.Where(team => team.Event == EventKind.LincolnDouglas).OrderBy(team => team.Rank).ToList();
        var pf = standings.Teams.Where(team => team.Event == EventKind.PublicForum).OrderBy(team => team.Rank).ToList();

        Assert.Equal(new[] { "alpha", "charlie", "bravo" }, ld.Select(team => team.SchoolId).ToArray());
        Assert.Equal(new[] { 1, 2, 3 }, ld.Select(team => team.Rank).ToArray());
        Assert.Equal(new[] { "alpha", "bravo" }, pf.Select(team => team.SchoolId).ToArray());
        Assert.Equal(new[] { 1, 2 }, pf.Select(team => team.Rank).ToArray());
    }

    private static SeasonEntry DebateEntry(
        string tournamentId,
        DateOnly date,
        string name,
        string school,
        int place,
        int pointsHint = 0,
        string? studentId = null,
        int? grade = null,
        string? schoolId = null)
    {
        _ = pointsHint;
        var id = studentId ?? name.ToLowerInvariant();
        var schoolKey = schoolId ?? school;
        return new SeasonEntry(
            tournamentId,
            tournamentId,
            date,
            true,
            TournamentKind.Invitational,
            EventKind.LincolnDouglas,
            true,
            8,
            40,
            false,
            false,
            false,
            false,
            tournamentId + ":" + id,
            schoolKey,
            school,
            place,
            false,
            0,
            false,
            false,
            new[] { new SeasonCompetitor(id, name, schoolKey, school, grade) });
    }

    private static SeasonEntry CongressEntry(string tournamentId, DateOnly date, TournamentKind kind) =>
        DebateEntry(tournamentId, date, "Ada", "edina", place: 12, studentId: "ada") with
        {
            Event = EventKind.Congress,
            TournamentKind = kind,
            EntryCount = 20,
            HasFinalSession = true,
            ReachedFinals = false,
            IsHouse = false
        };

    private static SeasonEntry Partnership(
        string tournamentId,
        DateOnly date,
        string entryId,
        int place,
        string first,
        string second,
        string schoolId = "edina") =>
        new(
            tournamentId,
            tournamentId,
            date,
            true,
            TournamentKind.Invitational,
            EventKind.PublicForum,
            true,
            8,
            40,
            false,
            false,
            false,
            false,
            entryId,
            schoolId,
            schoolId,
            place,
            false,
            0,
            false,
            false,
            new[]
            {
                new SeasonCompetitor(first.ToLowerInvariant(), first, schoolId, schoolId, null),
                new SeasonCompetitor(second.ToLowerInvariant(), second, schoolId, schoolId, null)
            });
}
