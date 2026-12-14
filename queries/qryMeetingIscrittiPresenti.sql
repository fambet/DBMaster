SELECT
  MeetingIscritti.CodiceAtleta
FROM
  Località
  INNER JOIN (
    MeetingIscritti
    INNER JOIN MeetingIscrizioni ON (
      MeetingIscritti.CodiceAtleta = MeetingIscrizioni.CodiceAtleta
    )
    AND (
      MeetingIscritti.IdLocalità = MeetingIscrizioni.IdLocalità
    )
  ) ON Località.IdLocalità = MeetingIscritti.IdLocalità
WHERE
  (
    (
      (MeetingIscrizioni.EsitoGara) <> 2
    )
    AND (
      (Località.DataManifestazione) <= CDate([Forms]![Inizio]![parametro1])
    )
  )
GROUP BY
  MeetingIscritti.CodiceAtleta;
