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
        Min(
          IIf(
            [MeetingIscrizioni]![EsitoGara] = 3
            And [MeetingIscrizioni]![CodiceSqualifica] = 9,
            4, [MeetingIscrizioni]![EsitoGara]
          )
        )
      ) <> 1
      And (
        Min(
          IIf(
            [MeetingIscrizioni]![EsitoGara] = 3
            And [MeetingIscrizioni]![CodiceSqualifica] = 9,
            4, [MeetingIscrizioni]![EsitoGara]
          )
        )
      ) <> 3
    )
  );
