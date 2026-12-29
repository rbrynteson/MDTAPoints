-- "Prelims" was once read as a sign of finals. Clear the flag where the sheet Tabroom posted shows only prelims.
-- These events have no finalists, so no points change.
UPDATE e
SET HasFinalSession = 0
FROM dbo.Events e
WHERE e.EventKind = N'Congress' AND e.HasFinalSession = 1
  AND NOT EXISTS (SELECT 1 FROM dbo.Entries en WHERE en.EventId = e.Id AND (en.ReachedFinals = 1 OR en.ReachedSemis = 1))
  AND CASE
        WHEN ISJSON(e.RawJson) = 1 AND JSON_VALUE(e.RawJson, '$[0].tag') = N'seed' THEN 1
        WHEN ISJSON(e.RawJson) = 1
            AND EXISTS (SELECT 1 FROM OPENJSON(CASE WHEN ISJSON(e.RawJson) = 1 THEN e.RawJson END, '$[0].results'))
            AND NOT EXISTS (
                SELECT 1 FROM OPENJSON(CASE WHEN ISJSON(e.RawJson) = 1 THEN e.RawJson END, '$[0].results') WITH (Place nvarchar(100) '$.place') r
                WHERE ISNULL(r.Place, N'') <> N'Prelim') THEN 1
        ELSE 0
      END = 1;
