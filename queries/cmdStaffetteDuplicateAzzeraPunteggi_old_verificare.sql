UPDATE
  Staffette
  LEFT JOIN Staffette_Duplicate_AzzeraPunteggi ON (
    Staffette.Registrazione = Staffette_Duplicate_AzzeraPunteggi.Registrazione
  )
  AND (
    Staffette.IdGaraLocalità = Staffette_Duplicate_AzzeraPunteggi.IdGaraLocalità
  )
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
        Staffette_Duplicate_AzzeraPunteggi.IdGaraLocalità
      ) Is Null
    )
    AND (
      (
        Staffette_Duplicate_AzzeraPunteggi.Registrazione
      ) Is Null
    )
  );
