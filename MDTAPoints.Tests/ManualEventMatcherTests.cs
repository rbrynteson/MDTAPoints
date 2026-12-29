using MDTAPoints.Core;

namespace MDTAPoints.Tests;

public class ManualEventMatcherTests
{
    private static readonly StoredEvent[] Events =
    {
        new(1, "Varsity LD", "LincolnDouglas", "Varsity"),
        new(2, "Senate", "Congress", "Varsity"),
        new(3, "House", "Congress", "Varsity"),
        new(4, "PF Gold", "PublicForum", "Varsity"),
        new(5, "PF Silver", "PublicForum", "Varsity")
    };

    [Theory]
    [InlineData("LincolnDouglas", "varsity ld", 1)]
    [InlineData("LincolnDouglas", "Lincoln-Douglas", 1)]
    [InlineData("LincolnDouglas", "Novice LD", null)]
    [InlineData("Congress", "House", 3)]
    [InlineData("Congress", "Congressional Debate", 2)]
    [InlineData("PublicForum", "PF Silver", 5)]
    [InlineData("Policy", "Policy", null)]
    public void An_added_entry_goes_to_the_named_event(string kind, string name, int? expected) =>
        Assert.Equal(expected, ManualEventMatcher.Find(kind, name, Events));

    [Fact]
    public void An_unclear_event_name_is_rejected()
    {
        var error = Assert.Throws<InvalidOperationException>(() => ManualEventMatcher.Find("PublicForum", "Public Forum", Events));
        Assert.Contains("PF Gold, PF Silver", error.Message, StringComparison.Ordinal);
    }
}
