SELECT
  ClassificaSocietà.Località,
  ClassificaSocietà.Piazzamento,
  ClassificaSocietà.Società,
  ClassificaSocietà.Punteggio INTO ClassificaSocietàEsp
FROM
  ClassificaSocietà
WHERE
  (
    (
      (ClassificaSocietà.IdLocalità) = [Forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    )
  )
ORDER BY
  ClassificaSocietà.Piazzamento;
