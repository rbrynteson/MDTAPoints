using MDTAPoints.Core;

namespace MDTAPoints.Tests;

public class CupSeasonTests
{
    [Theory]
    [InlineData(2026, 7, 1, 2026)]
    [InlineData(2026, 12, 31, 2026)]
    [InlineData(2027, 1, 9, 2026)]
    [InlineData(2027, 6, 30, 2026)]
    [InlineData(2027, 7, 1, 2027)]
    public void A_season_runs_from_july_through_june(int year, int month, int day, int expected)
    {
        var date = new DateOnly(year, month, day);
        var season = CupSeason.For(date);

        Assert.Equal(expected, season);
        Assert.InRange(date, CupSeason.Start(season), CupSeason.End(season));
    }

    [Fact]
    public void The_label_shows_both_years()
    {
        Assert.Equal("2026-27", CupSeason.Label(2026));
        Assert.Equal("2099-00", CupSeason.Label(2099));
    }

    [Fact]
    public void Last_season_stays_up_until_the_new_one_has_results()
    {
        var september = new DateOnly(2027, 9, 1);

        Assert.Equal(2026, CupSeason.Choose(null, new[] { 2026 }, september));
        Assert.Equal(2027, CupSeason.Choose(null, new[] { 2027, 2026 }, september));
        Assert.Equal(2026, CupSeason.Choose(2026, new[] { 2027, 2026 }, september));
        Assert.Equal(2027, CupSeason.Choose(null, Array.Empty<int>(), september));
        Assert.Equal(2026, CupSeason.Choose(-5, new[] { 2026 }, september));
    }
}
