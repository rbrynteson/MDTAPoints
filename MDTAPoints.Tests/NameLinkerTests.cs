using MDTAPoints.Core;

namespace MDTAPoints.Tests;

public class NameLinkerTests
{
    private static readonly KnownStudent[] School =
    {
        new("1", "edina", "matthew barlow", Array.Empty<string>()),
        new("2", "edina", "kate hale", new[] { "katherine hale" })
    };

    [Fact]
    public void Exact_name_and_saved_alias_link_automatically()
    {
        var exact = NameLinker.Classify("Matthew Barlow", "edina", School);
        var alias = NameLinker.Classify("Katherine Hale", "edina", School);

        Assert.Equal(LinkStatus.Linked, exact.Status);
        Assert.Equal("1", exact.StudentId);
        Assert.Equal(LinkStatus.Linked, alias.Status);
        Assert.Equal("2", alias.StudentId);
    }

    [Fact]
    public void Close_names_stay_unresolved_until_someone_confirms_them()
    {
        var decision = NameLinker.Classify("Matt Barlow", "edina", School);

        Assert.Equal(LinkStatus.Possible, decision.Status);
        Assert.Null(decision.StudentId);
        Assert.Equal("1", decision.SuggestedStudentId);
        Assert.False(NameLinker.CanPublish(new[] { decision.Status }));
    }

    [Fact]
    public void A_different_school_or_a_different_student_is_new()
    {
        var otherSchool = NameLinker.Classify("Matthew Barlow", "minnetonka", School);
        var otherStudent = NameLinker.Classify("Nora Finch", "edina", School);

        Assert.Equal(LinkStatus.New, otherSchool.Status);
        Assert.Equal(LinkStatus.New, otherStudent.Status);
        Assert.True(NameLinker.CanPublish(new[] { LinkStatus.Linked, LinkStatus.New }));
    }

    [Fact]
    public void A_new_name_is_checked_again_before_publishing()
    {
        var exact = NameLinker.Recheck("Matthew Barlow", "edina", null, School);
        var close = NameLinker.Recheck("Matt Barlow", "edina", null, School);
        var unknown = NameLinker.Recheck("Nora Finch", "edina", null, School);

        Assert.Equal(LinkStatus.Linked, exact.Status);
        Assert.Equal("1", exact.StudentId);
        Assert.Equal(LinkStatus.Possible, close.Status);
        Assert.Equal(LinkStatus.New, unknown.Status);
    }

    [Fact]
    public void A_student_turned_down_in_review_is_not_linked_when_publishing()
    {
        var sameName = NameLinker.Recheck("Matthew Barlow", "edina", "1", School);
        var addedSince = NameLinker.Recheck(
            "Matt Barlow",
            "edina",
            "1",
            School.Append(new KnownStudent("3", "edina", "matt barlow", Array.Empty<string>())));

        Assert.Equal(LinkStatus.New, sameName.Status);
        Assert.Equal(LinkStatus.Linked, addedSince.Status);
        Assert.Equal("3", addedSince.StudentId);
    }

    [Fact]
    public void Last_comma_first_normalizes_to_the_same_name()
    {
        Assert.Equal("matthew barlow", NameNormalizer.Normalize("Barlow, Matthew"));
    }
}
