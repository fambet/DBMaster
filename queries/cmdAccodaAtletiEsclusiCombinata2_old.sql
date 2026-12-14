INSERT INTO CodiciAtletaDaCancTemp (CodiceAtleta)
SELECT
  MeetingIscrizioni.CodiceAtleta
FROM
  MeetingIscrizioni
WHERE
  (
    (
      (MeetingIscrizioni.TempoGara) > 900
    )
    AND (
      (MeetingIscrizioni.EsitoGara) > 1
    )
  );
