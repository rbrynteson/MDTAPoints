using MDTAPoints.Core;

namespace MDTAPoints.Tests;

public class EventClassifierTests
{
    [Theory]
    [InlineData("Minnesota State University Mankato Invitational", TournamentKind.Invitational)]
    [InlineData("Minnesota State Mankato Debate", TournamentKind.Invitational)]
    [InlineData("Winona State Debate Tournament", TournamentKind.Invitational)]
    [InlineData("St. Cloud State Classic", TournamentKind.Invitational)]
    [InlineData("Minnesota State Debate Tournament", TournamentKind.State)]
    [InlineData("2027 State Congress", TournamentKind.State)]
    [InlineData("Classic Debate State Tournament", TournamentKind.State)]
    [InlineData("State Debate Tournament", TournamentKind.State)]
    [InlineData("MSHSL State at Minnesota State University", TournamentKind.State)]
    [InlineData("MSHSL Section Congress Debate", TournamentKind.Section)]
    [InlineData("Southern Minnesota District Tournament", TournamentKind.NsdaQualifier)]
    public void A_college_named_State_is_not_the_State_tournament(string name, TournamentKind expected)
    {
        Assert.Equal(expected, EventClassifier.SuggestKind(name));
    }

    [Theory]
    [InlineData("state", true)]
    [InlineData(" NsdaQualifier ", true)]
    [InlineData("Invitationl", false)]
    [InlineData("99", false)]
    [InlineData("1", false)]
    [InlineData("Section, State", false)]
    [InlineData("", false)]
    [InlineData(null, false)]
    public void Only_a_real_tournament_type_is_accepted(string? text, bool accepted)
    {
        Assert.Equal(accepted, EnumNames.TryRead<TournamentKind>(text, out _));
    }

    [Theory]
    [InlineData("Senate (JV-Varsity)", "open", true)]
    [InlineData("JV/Varsity Public Forum", null, true)]
    [InlineData("SENATE Congress (Varsity)", "open", true)]
    [InlineData("Varsity Lincoln-Douglas", "open", true)]
    [InlineData("JV Lincoln-Douglas", "open", false)]
    [InlineData("Novice Lincoln-Douglas", "open", false)]
    [InlineData("HOUSE Congress (Novice JV)", "novice", false)]
    [InlineData("Junior Varsity Public Forum", null, false)]
    [InlineData("JV Public Forum", "jv", false)]
    [InlineData("Lincoln-Douglas", "jv", false)]
    [InlineData("Lincoln-Douglas", "open", true)]
    public void Division_guess_treats_combined_jv_varsity_as_the_upper_event(string name, string? level, bool counted)
    {
        Assert.Equal(counted, EventClassifier.IsCountedDivision(name, level));
    }

    [Theory]
    [InlineData("Novice Lincoln-Douglas", null, Division.Novice)]
    [InlineData("JV Public Forum", "open", Division.JuniorVarsity)]
    [InlineData("Junior Varsity Public Forum", null, Division.JuniorVarsity)]
    [InlineData("Senate (JV-Varsity)", "open", Division.Varsity)]
    [InlineData("Lincoln-Douglas", "jv", Division.JuniorVarsity)]
    [InlineData("Lincoln-Douglas", "novice", Division.Novice)]
    [InlineData("Varsity Policy", null, Division.Varsity)]
    public void Division_is_varsity_jv_or_novice(string name, string? level, Division division)
    {
        Assert.Equal(division, EventClassifier.ClassifyDivision(name, level));
        Assert.Equal(division == Division.Varsity, EventClassifier.IsCountedDivision(name, level));
    }

    [Fact]
    public void Senate_jv_varsity_is_a_congress_event_worth_importing()
    {
        Assert.Equal(EventKind.Congress, EventClassifier.Classify("Senate (JV-Varsity)", 301, "congress"));
        Assert.True(EventClassifier.ShouldImport("Senate (JV-Varsity)", 301, "congress", "open"));
        Assert.False(EventClassifier.ShouldImport("JV Lincoln-Douglas", 102, "debate", "open"));
    }
}
