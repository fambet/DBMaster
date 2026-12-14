INSERT INTO CodiciAtletaDaCancTemp (CodiceAtleta)
SELECT
  MeetingIscrizioni.CodiceAtleta
FROM
  MeetingIscrizioni
WHERE
  (
    (
      (MeetingIscrizioni.IdLocalità) = [Forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    )
  )
GROUP BY
  MeetingIscrizioni.CodiceAtleta
HAVING
  (
    (
      (
        Min(MeetingIscrizioni.EsitoGara)
      ) > 1
    )
  );
