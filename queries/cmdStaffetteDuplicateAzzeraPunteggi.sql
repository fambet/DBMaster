UPDATE
  GareLocalità
  INNER JOIN (
    Staffette
    LEFT JOIN Staffette_Duplicate_AzzeraPunteggi ON (
      Staffette.IdGaraLocalità = Staffette_Duplicate_AzzeraPunteggi.IdGaraLocalità
    )
    AND (
      Staffette.Registrazione = Staffette_Duplicate_AzzeraPunteggi.Registrazione
    )
  ) ON GareLocalità.IdGaraLocalità = Staffette.IdGaraLocalità
SET
  Staffette.Punteggio2 = 0,
  Staffette.Punteggio = 0
WHERE
  (
    (
      (Staffette.EsitoGara) = 1
    )
    AND (
      (
        Staffette_Duplicate_AzzeraPunteggi.IdGaraLocalità
      ) Is Null
    )
    AND (
      (
        Staffette_Duplicate_AzzeraPunteggi.Registrazione
      ) Is Null
    )
    AND (
      (GareLocalità.IdLocalità) = [forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    )
  );
