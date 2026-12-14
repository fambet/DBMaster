SELECT
  MeetingAtleti.CodSocietà,
  Count(
    qryMeetingIscrittiPresenti.CodiceAtleta
  ) AS NumAtleti
FROM
  Società
  INNER JOIN (
    MeetingAtleti
    INNER JOIN qryMeetingIscrittiPresenti ON MeetingAtleti.CodiceAtleta = qryMeetingIscrittiPresenti.CodiceAtleta
  ) ON Società.CodSocietà = MeetingAtleti.CodSocietà
WHERE
  (
    (
      (Società.CodRegSocietà) = IIf(
        [forms]![Parametri]![Regione] = "ITA",
        [Società]![CodRegSocietà], [forms]![Parametri]![Regione]
      )
    )
    AND (
      (MeetingAtleti.TipoAtleta) = "a"
    )
  )
GROUP BY
  MeetingAtleti.CodSocietà;
