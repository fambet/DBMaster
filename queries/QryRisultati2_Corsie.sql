SELECT
  GareLocalità.IdGaraLocalità,
  MeetingIscrizioni.OrdinePartenza
FROM
  MeetingAtleti
  INNER JOIN (
    MeetingIscritti
    INNER JOIN (
      GareLocalità
      INNER JOIN MeetingIscrizioni ON GareLocalità.IdGaraLocalità = MeetingIscrizioni.IdGaraLocalità
    ) ON (
      MeetingIscritti.CodiceAtleta = MeetingIscrizioni.CodiceAtleta
    )
    AND (
      MeetingIscritti.IdLocalità = MeetingIscrizioni.IdLocalità
    )
  ) ON MeetingAtleti.CodiceAtleta = MeetingIscritti.CodiceAtleta
WHERE
  (
    (
      (GareLocalità.IdLocalità) = [LocalitàImp]
    )
  )
ORDER BY
  GareLocalità.IdGaraLocalità,
  MeetingIscrizioni.TempoIscrizione,
  MeetingAtleti.AnnoNascita,
  MeetingAtleti.Atleta;
