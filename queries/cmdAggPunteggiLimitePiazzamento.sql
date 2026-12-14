UPDATE
  qryVerificaPiazzamento
  INNER JOIN LimiteClassificaPunteggiValidi ON (
    qryVerificaPiazzamento.IdGaraLocalità = LimiteClassificaPunteggiValidi.IdGaraLocalità
  )
  AND (
    qryVerificaPiazzamento.Sesso = LimiteClassificaPunteggiValidi.Sesso
  )
  AND (
    qryVerificaPiazzamento.Categoria = LimiteClassificaPunteggiValidi.Categoria
  )
SET
  qryVerificaPiazzamento.Punteggio = 0
WHERE
  (
    (
      (
        qryVerificaPiazzamento.Piazzamento
      ) > [LimiteClassificaPunteggiValidi]![LimitePosizione]
    )
  );
