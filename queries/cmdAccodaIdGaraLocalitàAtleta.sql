INSERT INTO Y_TempGaraLocalitàAtleta (IdGaraLocalità, CodiceAtleta)
SELECT
  MeetingIscrizioni.IdGaraLocalità,
  MeetingIscrizioni.CodiceAtleta
FROM
  GareLocalità
  INNER JOIN (
    MeetingIscrizioni
    LEFT JOIN Y_TempSelGaraLocalitàAtleta ON (
      MeetingIscrizioni.CodiceAtleta = Y_TempSelGaraLocalitàAtleta.CodiceAtleta
    )
    AND (
      MeetingIscrizioni.IdGaraLocalità = Y_TempSelGaraLocalitàAtleta.IdGaraLocalità
    )
  ) ON GareLocalità.IdGaraLocalità = MeetingIscrizioni.IdGaraLocalità
WHERE
  (
    (
      (
        Y_TempSelGaraLocalitàAtleta.CodiceAtleta
      ) Is Null
    )
    AND (
      (
        Y_TempSelGaraLocalitàAtleta.IdGaraLocalità
      ) Is Null
    )
    AND (
      (GareLocalità.IdLocalità) = [forms]![ImpostaLocalitàmeeting]![CercaLocalità]
    )
  )
ORDER BY
  MeetingIscrizioni.Punteggio DESC;
