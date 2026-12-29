using MDTAPoints.Api.Data;

namespace MDTAPoints.Tests;

public class SchemaScriptTests
{
    [Fact]
    public void Startup_script_is_embedded_and_creates_the_season_tables()
    {
        var assembly = typeof(SchemaMigrator).Assembly;
        var names = assembly.GetManifestResourceNames()
            .Where(resource => resource.EndsWith(".sql", StringComparison.OrdinalIgnoreCase))
            .OrderBy(resource => resource, StringComparer.Ordinal)
            .ToArray();
        Assert.Equal(7, names.Length);
        Assert.Equal("001_create", names[0].Split('.')[^2]);
        Assert.Equal("002_entry_place", names[1].Split('.')[^2]);
        Assert.Equal("003_school_exclude", names[2].Split('.')[^2]);
        Assert.Equal("004_event_division", names[3].Split('.')[^2]);
        Assert.Equal("005_season_year", names[4].Split('.')[^2]);
        Assert.Equal("006_renamed_student_aliases", names[5].Split('.')[^2]);
        Assert.Equal("007_congress_finals_label", names[6].Split('.')[^2]);

        using var stream = assembly.GetManifestResourceStream(names[0]);
        Assert.NotNull(stream);
        using var reader = new StreamReader(stream);
        var sql = reader.ReadToEnd();
        Assert.Contains("CREATE TABLE dbo.Students", sql, StringComparison.Ordinal);
        Assert.Contains("CREATE TABLE dbo.Tournaments", sql, StringComparison.Ordinal);
        Assert.Contains("CREATE TABLE dbo.Users", sql, StringComparison.Ordinal);
        Assert.Contains("CREATE TABLE dbo.SchemaVersion", sql, StringComparison.Ordinal);

        using var placeStream = assembly.GetManifestResourceStream(names[1]);
        Assert.NotNull(placeStream);
        using var placeReader = new StreamReader(placeStream);
        var placeSql = placeReader.ReadToEnd();
        Assert.Contains("TabroomPlace", placeSql, StringComparison.Ordinal);
        Assert.Contains("PlaceNote", placeSql, StringComparison.Ordinal);

        using var divisionStream = assembly.GetManifestResourceStream(names[3]);
        Assert.NotNull(divisionStream);
        using var divisionReader = new StreamReader(divisionStream);
        var divisionSql = divisionReader.ReadToEnd();
        Assert.Contains("Division", divisionSql, StringComparison.Ordinal);
    }
}
