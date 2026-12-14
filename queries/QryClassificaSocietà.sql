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
  Nz([ClassificaSocietà]![Oro], 0) AS Oro,
  Nz(
    [ClassificaSocietà]![Argento], 0
  ) AS Argento,
  Nz([ClassificaSocietà]![Bronzo], 0) AS Bronzo,
  Fasce.DescFascia,
  Regioni.Codice AS Reg,
  ClassificaSocietà.NumGare AS GareDisputate,
  IIf(
    [ClassificaSocietà]![NumGare] > 0,
    Format(
      [ClassificaSocietà]![Punteggio] / [ClassificaSocietà]![NumGare],
      "0.000"
    ),
    ""
  ) AS Media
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
  LEFT JOIN Fasce ON [ClassificaSocietà].[IdFascia] = [Fasce].[IdFascia]
WHERE
  (
    (
      (
        [ClassificaSocietà]![Punteggio] + [ClassificaSocietà]![Base]
      ) > 0
    )
    AND (
      (Società.CodSocietà) <> DLookUp("CodiceFittizio", "DimCodici")
      And (Società.CodSocietà) <> IIf(
        [forms]![LocalitàDati]![EscludiOrgSocieta],
        [Forms]![LocalitàDati]![Organizzazione],
        "0"
      )
    )
    AND (
      (ClassificaSocietà.IdLocalità) = [forms]![impostaLocalitàmeeting]![CercaLocalità]
    )
  )
ORDER BY
  ClassificaSocietà.IdFascia,
  ClassificaSocietà.Piazzamento;
