TRANSFORM
  Max(
    MeetingIscrizioni.TempoIscrizione
  ) AS MaxDiTempoIscrizione
SELECT
  MeetingAtleti.Atleta,
  MeetingAtleti.Sesso,
  Società.Società
FROM
  (
    GareLocalità
    INNER JOIN (
      MeetingAtleti
      INNER JOIN (
        MeetingIscritti
        INNER JOIN MeetingIscrizioni ON (
          MeetingIscritti.CodiceAtleta = MeetingIscrizioni.CodiceAtleta
        )
        AND (
          MeetingIscritti.IdLocalità = MeetingIscrizioni.IdLocalità
        )
      ) ON MeetingAtleti.CodiceAtleta = MeetingIscritti.CodiceAtleta
    ) ON GareLocalità.IdGaraLocalità = MeetingIscrizioni.IdGaraLocalità
  )
  INNER JOIN Società ON MeetingAtleti.CodSocietà = Società.CodSocietà
GROUP BY
  MeetingAtleti.Atleta,
  MeetingAtleti.Sesso,
  Società.Società
PIVOT
  GareLocalità.IdGara;
