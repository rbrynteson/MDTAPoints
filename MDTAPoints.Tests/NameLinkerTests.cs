using MDTAPoints.Core;

namespace MDTAPoints.Tests;

public class NameLinkerTests
{
    private static readonly KnownStudent[] School =
    {
        new("1", "edina", "matthew bartley", Array.Empty<string>()),
        new("2", "edina", "kate hu", new[] { "katherine hu" })
    };

    [Fact]
    public void Exact_name_and_saved_alias_link_automatically()
    {
        var exact = NameLinker.Classify("Matthew Bartley", "edina", School);
        var alias = NameLinker.Classify("Katherine Hu", "edina", School);

        Assert.Equal(LinkStatus.Linked, exact.Status);
        Assert.Equal("1", exact.StudentId);
        Assert.Equal(LinkStatus.Linked, alias.Status);
        Assert.Equal("2", alias.StudentId);
    }

    [Fact]
    public void Close_names_stay_unresolved_until_someone_confirms_them()
    {
        var decision = NameLinker.Classify("Matt Bartley", "edina", School);

        Assert.Equal(LinkStatus.Possible, decision.Status);
        Assert.Null(decision.StudentId);
        Assert.Equal("1", decision.SuggestedStudentId);
        Assert.False(NameLinker.CanPublish(new[] { decision.Status }));
    }

    [Fact]
    public void A_different_school_or_a_different_student_is_new()
    {
        var otherSchool = NameLinker.Classify("Matthew Bartley", "minnetonka", School);
        var otherStudent = NameLinker.Classify("Sunny Baldwin", "edina", School);

        Assert.Equal(LinkStatus.New, otherSchool.Status);
        Assert.Equal(LinkStatus.New, otherStudent.Status);
        Assert.True(NameLinker.CanPublish(new[] { LinkStatus.Linked, LinkStatus.New }));
    }

    [Fact]
    public void A_new_name_is_checked_again_before_publishing()
    {
        var exact = NameLinker.Recheck("Matthew Bartley", "edina", null, School);
        var close = NameLinker.Recheck("Matt Bartley", "edina", null, School);
        var unknown = NameLinker.Recheck("Sunny Baldwin", "edina", null, School);

        Assert.Equal(LinkStatus.Linked, exact.Status);
        Assert.Equal("1", exact.StudentId);
        Assert.Equal(LinkStatus.Possible, close.Status);
        Assert.Equal(LinkStatus.New, unknown.Status);
    }

    [Fact]
    public void A_student_turned_down_in_review_is_not_linked_when_publishing()
    {
        var sameName = NameLinker.Recheck("Matthew Bartley", "edina", "1", School);
        var addedSince = NameLinker.Recheck(
            "Matt Bartley",
            "edina",
            "1",
            School.Append(new KnownStudent("3", "edina", "matt bartley", Array.Empty<string>())));

        Assert.Equal(LinkStatus.New, sameName.Status);
        Assert.Equal(LinkStatus.Linked, addedSince.Status);
        Assert.Equal("3", addedSince.StudentId);
    }

    [Fact]
    public void Last_comma_first_normalizes_to_the_same_name()
    {
        Assert.Equal("matthew bartley", NameNormalizer.Normalize("Bartley, Matthew"));
    }
}
