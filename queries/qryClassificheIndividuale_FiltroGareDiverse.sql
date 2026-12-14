SELECT
  ClassificaIndividuale_MiglioriPunteggi.CodiceAtleta
FROM
  ClassificaIndividuale_MiglioriPunteggi
WHERE
  (
    (
      (
        ClassificaIndividuale_MiglioriPunteggi.NumGara
      ) >= [Forms]![ClassificheStagionali]![NumGareObbligatorie]
    )
  )
GROUP BY
  ClassificaIndividuale_MiglioriPunteggi.CodiceAtleta;
