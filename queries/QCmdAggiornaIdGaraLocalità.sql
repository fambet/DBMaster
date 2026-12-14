UPDATE
  (
    MeetingIscrizioni
    INNER JOIN GareLocalità AS GareLocalità_1 ON (
      MeetingIscrizioni.IdGaraLocalità = GareLocalità_1.IdGaraLocalità
    )
    AND (
      GareLocalità_1.IdLocalità = GareLocalità.IdLocalità
    )
    AND (
      GareLocalità_1.IdGara = GareLocalità.IdGara
    )
  )
  INNER JOIN (
    GareLocalità
    INNER JOIN MeetingAtleti ON GareLocalità.Sesso = MeetingAtleti.Sesso
  ) ON MeetingAtleti.CodiceAtleta = MeetingIscrizioni.CodiceAtleta
SET
  MeetingIscrizioni.IdGaraLocalità = [GareLocalità]![IdGaraLocalità]
WHERE
  MeetingAtleti.CodiceAtleta = [Forms]![MeetingAtleti]![CodiceAtleta];
