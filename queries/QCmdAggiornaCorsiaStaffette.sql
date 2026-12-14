UPDATE
  (
    (
      GareLocalità
      INNER JOIN AssegnazioneCorsie ON GareLocalità.Corsie = AssegnazioneCorsie.NumCorsie
    )
    INNER JOIN StampaProgramma ON GareLocalità.IdgaraLocalità = StampaProgramma.IdGaraLocalità
  )
  INNER JOIN Staffette ON (
    AssegnazioneCorsie.Ordine = Staffette.OrdinePartenza
  )
  AND (
    GareLocalità.IdgaraLocalità = Staffette.IdGaraLocalità
  )
SET
  Staffette.Corsia = AssegnazioneCorsie!Corsia;
