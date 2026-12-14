SELECT
  ClassificaIndividuale_MiglioriPunteggi_Finale.CodiceAtleta,
  Count(
    ClassificaIndividuale_MiglioriPunteggi_Finale.IdgaraLocalità
  ) AS NumTotaleGare
FROM
  ClassificaIndividuale_MiglioriPunteggi_Finale
GROUP BY
  ClassificaIndividuale_MiglioriPunteggi_Finale.CodiceAtleta;
