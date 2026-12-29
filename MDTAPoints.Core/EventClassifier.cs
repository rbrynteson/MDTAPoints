namespace MDTAPoints.Core;

public static class EventClassifier
{
    public static EventKind? Classify(string eventName, int? nsdaCategory, string? type)
    {
        var name = eventName.ToLowerInvariant();
        var eventType = type?.ToLowerInvariant() ?? "";

        if (name.Contains("congress") || eventType == "congress" || nsdaCategory == 301)
        {
            return EventKind.Congress;
        }

        if (name.Contains("classic"))
        {
            return EventKind.Classic;
        }

        if (name.Contains("public forum") || name.Contains(" pf") || name.StartsWith("pf") || nsdaCategory == 104)
        {
            return EventKind.PublicForum;
        }

        if (name.Contains("lincoln") || name.Contains(" ld") || name.StartsWith("ld") || nsdaCategory == 102)
        {
            return EventKind.LincolnDouglas;
        }

        if (name.Contains("policy") || name.Contains("cross-ex") || name.Contains("cross ex") || name.Contains(" cx") || nsdaCategory is 101 or 103)
        {
            return EventKind.Policy;
        }

        return null;
    }

    public static Division ClassifyDivision(string eventName, string? level = null)
    {
        var name = eventName.ToLowerInvariant();
        var tokens = name.Split(new[] { ' ', '(', ')', '/', '-', '&' }, StringSplitOptions.RemoveEmptyEntries);
        if (name.Contains("novice") || tokens.Contains("nov"))
        {
            return Division.Novice;
        }

        var hasJv = tokens.Contains("jv");
        var hasVarsity = tokens.Contains("varsity") || tokens.Contains("var") || tokens.Contains("open");
        // "Senate (JV-Varsity)" is one upper division. "Junior Varsity Public Forum" is not.
        if (hasJv && hasVarsity)
        {
            return Division.Varsity;
        }

        if (hasJv || name.Contains("junior varsity"))
        {
            return Division.JuniorVarsity;
        }

        var value = level?.Trim().ToLowerInvariant();
        if (value is "novice" or "beginner")
        {
            return Division.Novice;
        }

        if (value is "jv" or "junior")
        {
            return Division.JuniorVarsity;
        }

        return Division.Varsity;
    }

    public static bool IsCountedDivision(string eventName, string? level = null) =>
        ClassifyDivision(eventName, level) == Division.Varsity;

    public static bool ShouldImport(string eventName, int? nsdaCategory, string? type, string? level = null) =>
        Classify(eventName, nsdaCategory, type) is not null && IsCountedDivision(eventName, level);

    public static bool IsHouse(string eventName) =>
        eventName.Contains("house", StringComparison.OrdinalIgnoreCase);

    public static TournamentKind SuggestKind(string tournamentName)
    {
        var words = Words(tournamentName);
        if (words.Contains("section"))
        {
            return TournamentKind.Section;
        }

        if (words.Contains("festival") || words.Contains("mshsl") || NamesStateTournament(tournamentName))
        {
            return TournamentKind.State;
        }

        if (words.Contains("nsda") || words.Contains("nfl") || words.Contains("district"))
        {
            return TournamentKind.NsdaQualifier;
        }

        return TournamentKind.Invitational;
    }

    // Words that show "State" is part of a college's name, or that the meet is an invitational there.
    private static readonly HashSet<string> CollegeWords = new(StringComparer.Ordinal)
    {
        "university", "univ", "college", "campus", "invitational", "invite", "mankato", "moorhead"
    };

    // Words that can come before "State" in the name of the State tournament. "Winona State" is a school.
    private static readonly HashSet<string> StateLeads = new(StringComparer.Ordinal)
    {
        "the", "mn", "minnesota", "mdta", "debate", "congress", "congressional", "classic", "policy", "speech",
        "forum", "pf", "douglas", "ld", "school", "hs", "a", "aa"
    };

    private static bool NamesStateTournament(string tournamentName)
    {
        var words = WordList(tournamentName);
        return !words.Any(CollegeWords.Contains)
            && words.Where((word, index) => word == "state"
                && (index == 0 || StateLeads.Contains(words[index - 1]) || words[index - 1].All(char.IsDigit))).Any();
    }

    private static HashSet<string> Words(string text) => WordList(text).ToHashSet(StringComparer.Ordinal);

    private static string[] WordList(string text) =>
        text.ToLowerInvariant()
            .Split(new[] { ' ', '(', ')', '/', '-', ',' }, StringSplitOptions.RemoveEmptyEntries);
}
