SELECT
  ClassificaSocietaPerformance.Punteggio,
  ClassificaSocietaPerformance.Punteggio AS Punti,
  ClassificaSocietaPerformance.Piazzamento
FROM
  ClassificaSocietaPerformance
WHERE
  (
    (
      (
        ClassificaSocietaPerformance.Punteggio
      ) > 0
    )
    AND (
      (
        ClassificaSocietaPerformance.IdLocalità
      ) = [Forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    )
  )
ORDER BY
  ClassificaSocietaPerformance.Punteggio DESC;
