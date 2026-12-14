SELECT
  GareLocalità.Turno,
  GareLocalità.GaraNum,
  GareLocalità.IdgaraLocalità,
  Distanze.Decrescente,
  Staffette.OrdinePartenza,
  Staffette.Serie,
  GareLocalità.Corsie,
  [Staffette]![OrdineTempoIscrizione] AS PosizioneTempoIscrizione,
  IIf([min] = 0
  And [sec] = 0, 0, 1) AS TempoZero,
  Staffette.OrdineTempoIscrizione
FROM
  Distanze
  INNER JOIN (
    (
      GareLocalità
      INNER JOIN StampaProgramma ON GareLocalità.IdgaraLocalità = StampaProgramma.IdGaraLocalità
    )
    INNER JOIN Staffette ON GareLocalità.IdgaraLocalità = Staffette.IdGaraLocalità
  ) ON Distanze.IdGara = GareLocalità.IdGara
WHERE
  (
    (
      (GareLocalità.Livello) = "d"
    )
    AND (
      (Staffette.GaraAssente) = False
      AND Staffette.AssenzaOnLine = False
    )
  )
ORDER BY
  GareLocalità.Turno,
  GareLocalità.GaraNum,
  Staffette.Serie,
  [Staffette]![OrdineTempoIscrizione],
  IIf([min] = 0
  And [sec] = 0, 0, 1) DESC;
