SELECT
  ClassificaSocietà.IdFascia,
  ClassificaSocietà.CodSocietà,
  ClassificaSocietà.Base,
  [ClassificaSocietà]![Punteggio] + [ClassificaSocietà]![Base] AS Punteggio,
  ClassificaSocietà.Punteggio AS Punti,
  ClassificaSocietà.Oro,
  ClassificaSocietà.Argento,
  ClassificaSocietà.Bronzo,
  ClassificaSocietà.Piazzamento
FROM
  ClassificaSocietà
WHERE
  (
    (
      (ClassificaSocietà.CodSocietà) <> IIf(
        [forms]![LocalitàDati]![EscludiOrgSocieta],
        [Forms]![LocalitàDati]![Organizzazione],
        "0"
      )
    )
    AND (
      (
        [ClassificaSocietà]![Punteggio] + [ClassificaSocietà]![Base]
      ) > 0
    )
    AND (
      (ClassificaSocietà.IdLocalità) = [Forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    )
  )
ORDER BY
  Nz(
    [ClassificaSocietà].[IdFascia],
    0
  ),
  [ClassificaSocietà]![Punteggio] + [ClassificaSocietà]![Base] DESC,
  ClassificaSocietà.Oro DESC,
  ClassificaSocietà.Argento DESC,
  ClassificaSocietà.Bronzo DESC;
