UPDATE
  GareLocalità
  INNER JOIN (
    Staffette
    LEFT JOIN Staffette_Duplicate_AzzeraPunteggi ON Staffette.Registrazione = Staffette_Duplicate_AzzeraPunteggi.Registrazione
  ) ON GareLocalità.IdGaraLocalità = Staffette.IdGaraLocalità
SET
  Staffette.Punteggio2 = 0,
  Staffette.Punteggio = 0,
  Staffette.PuntiTab = 0
WHERE
  (
    (
      (Staffette.EsitoGara) = 1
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
