-- Renaming a student used to drop the name Tabroom posts. Bring those names back from published results.
INSERT INTO dbo.StudentAliases (StudentId, NormalizedName)
SELECT DISTINCT c.StudentId, c.NormalizedName
FROM dbo.EntryCompetitors c
INNER JOIN dbo.Entries en ON en.Id = c.EntryId
INNER JOIN dbo.Events e ON e.Id = en.EventId
INNER JOIN dbo.Tournaments t ON t.Id = e.TournamentId
INNER JOIN dbo.Students s ON s.Id = c.StudentId
WHERE t.Status = N'Published' AND c.LinkStatus = N'Linked'
  AND c.NormalizedName <> N'' AND c.NormalizedName <> s.NormalizedName
  AND NOT EXISTS (SELECT 1 FROM dbo.StudentAliases a WHERE a.StudentId = c.StudentId AND a.NormalizedName = c.NormalizedName);
