SELECT
  ClassificaIndividuale_MiglioriPunteggi_Finale.CodiceAtleta
FROM
  ClassificaIndividuale_MiglioriPunteggi_Finale
WHERE
  (
    (
      (
        ClassificaIndividuale_MiglioriPunteggi_Finale.NumGara
      ) >= [Forms]![ClassificheStagionali]![NumGare]
    )
  )
GROUP BY
  ClassificaIndividuale_MiglioriPunteggi_Finale.CodiceAtleta;
