SELECT
  ClassificaSocietà.CodSocietà,
  qryIscrittiSocietàPerMedia.GareDisputate,
  Format(
    [ClassificaSocietà]![Punteggio] / [qryIscrittiSocietàPerMedia]![GareDisputate],
    "Standard"
  ) AS Media
FROM
  ClassificaSocietà
  INNER JOIN qryIscrittiSocietàPerMedia ON ClassificaSocietà.CodSocietà = qryIscrittiSocietàPerMedia.CodSocietà
WHERE
  (
    (
      (ClassificaSocietà.IdLocalità) = [forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    )
  )
ORDER BY
  Format(
    [ClassificaSocietà]![Punteggio] / [qryIscrittiSocietàPerMedia]![GareDisputate],
    "Standard"
  ) DESC,
  ClassificaSocietà.Piazzamento;
