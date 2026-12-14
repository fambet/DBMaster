UPDATE DISTINCTROW
  MeetingAtleti
  INNER JOIN (
    Località
    INNER JOIN (
      MeetingIscrizioni
      INNER JOIN GareLocalità ON (
        MeetingIscrizioni.IdLocalità = GareLocalità.IdLocalità
      )
      AND (
        MeetingIscrizioni.IdGara = GareLocalità.IdGara
      )
    ) ON Località.IdLocalità = MeetingIscrizioni.IdLocalità
  ) ON MeetingAtleti.CodiceAtleta = MeetingIscrizioni.CodiceAtleta
SET
  MeetingIscrizioni.PiazzamentoVeterani = 0
WHERE
  (
    (
      (
        MeetingIscrizioni.IdGaraLocalità
      ) = [IdGaraDef]
    )
  );
