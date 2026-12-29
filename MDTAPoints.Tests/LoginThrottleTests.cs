using MDTAPoints.Api.Data;
using MDTAPoints.Api.Services;

namespace MDTAPoints.Tests;

public class LoginThrottleTests
{
    private readonly Clock _clock = new();

    [Fact]
    public void The_sixth_attempt_from_one_address_waits_for_the_window_to_end()
    {
        var throttle = new LoginThrottle(_clock);
        Assert.All(Enumerable.Range(1, 5), _ => Assert.True(throttle.TryBegin("1", "a")));

        Assert.False(throttle.TryBegin("1", "a"));
        Assert.True(throttle.TryBegin("1", "b"));
        Assert.True(throttle.TryBegin("2", "a"));

        _clock.Now += LoginThrottle.Window;
        Assert.True(throttle.TryBegin("1", "a"));
    }

    [Fact]
    public void Changing_addresses_does_not_give_unlimited_attempts()
    {
        var throttle = new LoginThrottle(_clock);
        var allowed = Enumerable.Range(1, 200).Count(address => throttle.TryBegin("1", address.ToString()));

        Assert.Equal(LoginThrottle.AttemptsPerAccount, allowed);
    }

    [Fact]
    public void Attempts_sent_together_are_all_counted()
    {
        var throttle = new LoginThrottle(_clock);
        var allowed = 0;
        Parallel.For(0, 100, _ =>
        {
            if (throttle.TryBegin("1", "a"))
            {
                Interlocked.Increment(ref allowed);
            }
        });

        Assert.Equal(LoginThrottle.AttemptsPerAddress, allowed);
    }

    [Fact]
    public void Signing_in_clears_earlier_mistakes()
    {
        var throttle = new LoginThrottle(_clock);
        for (var round = 0; round < 20; round++)
        {
            Assert.All(Enumerable.Range(1, 4), _ => Assert.True(throttle.TryBegin("1", "a")));
            throttle.Succeeded("1", "a");
        }
    }

    [Fact]
    public void A_flood_of_names_still_leaves_each_name_limited()
    {
        var throttle = new LoginThrottle(_clock);
        for (var index = 0; index < 12000; index++)
        {
            throttle.TryBegin("?" + index, "a");
        }

        Assert.Equal(5, Enumerable.Range(1, 10).Count(_ => throttle.TryBegin("1", "a")));
    }

    [Fact]
    public void An_unknown_user_never_matches()
    {
        Assert.False(CupDatabase.PasswordMatches(null, ""));
        Assert.False(CupDatabase.PasswordMatches(null, "anything"));
    }

    private sealed class Clock : TimeProvider
    {
        public DateTimeOffset Now { get; set; } = new(2026, 12, 29, 12, 0, 0, TimeSpan.Zero);

        public override DateTimeOffset GetUtcNow() => Now;
    }
}
