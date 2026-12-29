namespace MDTAPoints.Tabroom;

public static class TabroomCookie
{
    public const string Name = "TabroomToken";

    public static bool TryRead(HttpResponseMessage response, out string value, out DateTimeOffset? expires)
    {
        value = "";
        expires = null;
        if (!response.Headers.TryGetValues("Set-Cookie", out var cookies))
        {
            return false;
        }

        foreach (var header in cookies)
        {
            if (TryParse(header, out value, out expires))
            {
                return true;
            }
        }

        return false;
    }

    public static bool TryParse(string setCookie, out string value, out DateTimeOffset? expires)
    {
        value = "";
        expires = null;
        if (string.IsNullOrWhiteSpace(setCookie))
        {
            return false;
        }

        var parts = setCookie.Split(';');
        var first = parts[0].Trim();
        var split = first.IndexOf('=');
        if (split <= 0)
        {
            return false;
        }

        var name = first[..split].Trim();
        if (!name.Equals(Name, StringComparison.OrdinalIgnoreCase))
        {
            return false;
        }

        value = first[(split + 1)..].Trim().Trim('"');
        if (value.Length == 0)
        {
            return false;
        }

        DateTimeOffset? maxAgeExpires = null;
        DateTimeOffset? expiresAt = null;
        foreach (var part in parts.Skip(1))
        {
            var piece = part.Trim();
            var eq = piece.IndexOf('=');
            var attribute = (eq < 0 ? piece : piece[..eq]).Trim();
            var attributeValue = eq < 0 ? "" : piece[(eq + 1)..].Trim().Trim('"');
            if (attribute.Equals("Max-Age", StringComparison.OrdinalIgnoreCase)
                && int.TryParse(attributeValue, System.Globalization.NumberStyles.Integer, System.Globalization.CultureInfo.InvariantCulture, out var seconds))
            {
                maxAgeExpires = DateTimeOffset.UtcNow.AddSeconds(seconds);
            }
            else if (attribute.Equals("Expires", StringComparison.OrdinalIgnoreCase)
                && DateTimeOffset.TryParse(attributeValue, System.Globalization.CultureInfo.InvariantCulture, System.Globalization.DateTimeStyles.AssumeUniversal, out var parsed))
            {
                expiresAt = parsed;
            }
        }

        expires = maxAgeExpires ?? expiresAt;
        return true;
    }

    public static string Header(string token) => $"{Name}={token}";
}
