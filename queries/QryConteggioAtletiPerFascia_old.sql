SELECT
  qryMeetingIscrittiPresenti.IdLocalità AS Espr1,
  MeetingAtleti.CodSocietà,
  Count(
    qryMeetingIscrittiPresenti.CodiceAtleta
  ) AS NumAtleti
FROM
  (
    Società
    INNER JOIN (
      MeetingAtleti
      INNER JOIN qryMeetingIscrittiPresenti ON MeetingAtleti.CodiceAtleta = qryMeetingIscrittiPresenti.CodiceAtleta
    ) ON Società.CodSocietà = MeetingAtleti.CodSocietà
  ),
  Località
WHERE
  (
    (
      (Località.DataManifestazione) <= CDate([Forms]![Inizio]![parametro1])
    )
    AND (
      (Località.TipoCampionato) = 1
    )
    AND (
      (Società.Regione) = [forms]![Parametri]![Regione]
    )
    AND (
      (MeetingAtleti.TipoAtleta) = "m"
    )
  )
GROUP BY
  qryMeetingIscrittiPresenti.IdLocalità,
  MeetingAtleti.CodSocietà;
