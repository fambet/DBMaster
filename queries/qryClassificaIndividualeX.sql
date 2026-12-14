TRANSFORM
  Max(
    [ClassificaIndividuale_MiglioriPunteggi_Finale]![IdGara] & " " & Format(
      [ClassificaIndividuale_MiglioriPunteggi_Finale]![Punteggio],
      "Standard"
    )
  ) AS Valore
SELECT
  ClassificaIndividuale.PiazzamentoAss,
  ClassificaIndividuale.Piazzamento,
  ClassificaIndividuale.CodiceAtleta,
  ClassificaIndividuale.Atleta AS Atletatxt,
  ClassificaIndividuale.Ori AS oritxt,
  ClassificaIndividuale.Societa,
  ClassificaIndividuale.AnnoNascita,
  ClassificaIndividuale.Sesso,
  DescSesso.Desc AS DescSesso,
  DescCategorie.DescCategoria AS Categ,
  ClassificaIndividuale.Categoria AS Cat,
  ClassificaIndividuale.TotaleGareValide,
  [ClassificaIndividuale]![Punti] AS Punti,
  [Atletatxt] & " (" & [oritxt] & " ori)" AS Atleta
FROM
  (
    (
      (
        ClassificaIndividuale
        INNER JOIN DescCategorie ON ClassificaIndividuale.Categoria = DescCategorie.Categoria
      )
      INNER JOIN DescSesso ON ClassificaIndividuale.Sesso = DescSesso.Sesso
    )
    INNER JOIN ClassificaIndividuale_MiglioriPunteggi_Finale ON ClassificaIndividuale.CodiceAtleta = ClassificaIndividuale_MiglioriPunteggi_Finale.CodiceAtleta
  )
  LEFT JOIN Località ON ClassificaIndividuale_MiglioriPunteggi_Finale.IdLocalità = Località.IdLocalità
WHERE
  (
    (
      (
        ClassificaIndividuale.Piazzamento
      ) <= [Forms]![ClassificheStagionali]![InClassifica]
    )
  )
GROUP BY
  ClassificaIndividuale.PiazzamentoAss,
  ClassificaIndividuale.Piazzamento,
  ClassificaIndividuale.CodiceAtleta,
  ClassificaIndividuale.Atleta,
  ClassificaIndividuale.Ori,
  ClassificaIndividuale.Societa,
  ClassificaIndividuale.AnnoNascita,
  ClassificaIndividuale.Sesso,
  DescSesso.Desc,
  DescCategorie.DescCategoria,
  ClassificaIndividuale.Categoria,
  ClassificaIndividuale.TotaleGareValide,
  [ClassificaIndividuale]![Punti],
  ClassificaIndividuale_MiglioriPunteggi_Finale.IdLocalità
ORDER BY
  ClassificaIndividuale.Sesso,
  ClassificaIndividuale.Categoria,
  ClassificaIndividuale.TotaleGareValide DESC,
  [ClassificaIndividuale]![Punti] DESC
PIVOT
  ClassificaIndividuale_MiglioriPunteggi_Finale.NumGara In (1, 2, 3, 4, 5, 6, 7, 8);
