SELECT
  First(MeetingAtleti.Atleta) AS AtletaCampo,
  First(MeetingAtleti.Sesso) AS SessoCampo,
  First(MeetingAtleti.AnnoNascita) AS AnnoNascitaCampo,
  First(MeetingAtleti.CodSocietà) AS CodSocietàCampo,
  Count(MeetingAtleti.Atleta) AS NumDuplicati
FROM
  MeetingAtleti
GROUP BY
  MeetingAtleti.Atleta,
  MeetingAtleti.Sesso,
  MeetingAtleti.AnnoNascita,
  MeetingAtleti.CodSocietà
HAVING
  (
    (
      (
        Count(MeetingAtleti.Atleta)
      ) > 1
    )
    AND (
      (
        Count(MeetingAtleti.CodSocietà)
      ) > 1
    )
  );
