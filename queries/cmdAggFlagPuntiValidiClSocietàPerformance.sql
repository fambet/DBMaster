UPDATE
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
SET
  MeetingIscrizioni.PuntiValidiClSocietàPerformance = False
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
  );
