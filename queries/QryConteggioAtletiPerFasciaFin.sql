SELECT
  MeetingAtleti.CodSocietà,
  Società.Società,
  Count(
    qryMeetingIscrittiPresentiFin.CodiceAtleta
  ) AS NumAtleti
FROM
  (
    Società
    INNER JOIN MeetingAtleti ON Società.CodSocietà = MeetingAtleti.CodSocietà
  )
  INNER JOIN qryMeetingIscrittiPresentiFin ON MeetingAtleti.CodiceAtleta = qryMeetingIscrittiPresentiFin.CodiceAtleta
WHERE
  (
    (
      (Società.CodRegSocietà) = [forms]![Parametri]![Regione]
    )
    AND (
      (MeetingAtleti.TipoAtleta) = "m"
    )
  )
GROUP BY
  MeetingAtleti.CodSocietà,
  Società.Società
ORDER BY
  Count(
    qryMeetingIscrittiPresentiFin.CodiceAtleta
  ) DESC;
