UPDATE
  LimiteClassificaPunteggiValidi
  INNER JOIN Staffette ON (
    LimiteClassificaPunteggiValidi.IdGaraLocalità = Staffette.IdGaraLocalità
  )
  AND (
    LimiteClassificaPunteggiValidi.Categoria = Staffette.CategoriaStaffetta
  )
  AND (
    LimiteClassificaPunteggiValidi.Sesso = Staffette.Sesso
  )
SET
  Staffette.Punteggio = 0
WHERE
  (
    (
      (Staffette.Piazzamento) > [LimiteClassificaPunteggiValidi]![LimitePosizione]
    )
  );
