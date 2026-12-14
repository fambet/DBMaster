SELECT
  Località.IdLocalità,
  [Località].[Descrizione] AS DescLocalità,
  [ClassificaSocietà]![Punteggio] + [ClassificaSocietà]![Base] AS Punteggio,
  [ClassificaSocietà]![Punteggio] AS Punti,
  ClassificaSocietà.Base,
  ClassificaSocietà.IdFascia,
  ClassificaSocietà.Piazzamento,
  [Piazzamento] & ")" AS PiazzamentoTxt,
  Società.Società,
  Regioni.Regione,
  ClassificaSocietà.Note,
  ClassificaSocietà.Oro,
  ClassificaSocietà.Argento,
  ClassificaSocietà.Bronzo,
  Fasce.DescFascia,
  ClassificaSocietà.NumGare AS GareDisputate,
  Format(
    [ClassificaSocietà]![Punteggio] / [ClassificaSocietà]![NumGare],
    "Standard"
  ) AS Media,
  Regioni.Codice AS Reg
FROM
  (
    (
      (
        Località
        INNER JOIN ClassificaSocietà ON [Località].[IdLocalità] = [ClassificaSocietà].[IdLocalità]
      )
      INNER JOIN Società ON [ClassificaSocietà].[CodSocietà] = [Società].[CodSocietà]
    )
    INNER JOIN Regioni ON [Società].[Regione] = [Regioni].[Codice]
  )
  INNER JOIN Fasce ON [ClassificaSocietà].[IdFascia] = [Fasce].[IdFascia]
WHERE
  (
    (
      (
        [ClassificaSocietà]![Punteggio] + [ClassificaSocietà]![Base]
      ) > 0
    )
    AND (
      (ClassificaSocietà.IdFascia) >= IIf(
        [Località]![TipoCampionato] = 1, 1,
        0
      )
    )
    AND (
      (ClassificaSocietà.Piazzamento) > 0
    )
    AND (
      (Società.CodSocietà) <> DLookUp("CodiceFittizio", "DimCodici")
    )
    AND (
      (ClassificaSocietà.IdLocalità) = [forms]![impostaLocalitàmeeting]![CercaLocalità]
    )
  )
ORDER BY
  ClassificaSocietà.IdFascia,
  ClassificaSocietà.Piazzamento;
