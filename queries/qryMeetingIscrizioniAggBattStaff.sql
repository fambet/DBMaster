SELECT
  Staffette.IdGaraLocalità,
  0 + 0 AS GruppoEtà,
  Staffette.Serie,
  Staffette.Batteria,
  Staffette.OrdineTempoIscrizione,
  [Staffette]![OrdineTempoIscrizione] AS PosizioneTempoIscrizione,
  Staffette.Corsia,
  Staffette.OrdinePartenza,
  Staffette.SerieCrono
FROM
  GareLocalità
  INNER JOIN Staffette ON GareLocalità.IdgaraLocalità = Staffette.IdGaraLocalità
WHERE
  (
    (
      (Staffette.GaraAssente) = False
      AND Staffette.AssenzaOnLine = False
    )
  )
ORDER BY
  Staffette.IdGaraLocalità,
  0 + 0,
  Staffette.OrdineTempoIscrizione;
