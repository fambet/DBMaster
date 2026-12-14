INSERT INTO StatisticaTxt (FineGruppo, Descrizione, Valore)
SELECT
  True AS FineGruppo,
  "Atleta Presente con una gara non effettuata" AS Descrizione,
  Count(
    [QryConteggioIscrizioniPerAtleta].[CodiceAtleta]
  ) AS Valore
FROM
  QryConteggioIscrizioniPerAtleta
  INNER JOIN QryConteggioPresenzePerAtleta ON [QryConteggioIscrizioniPerAtleta].[CodiceAtleta] = [QryConteggioPresenzePerAtleta].[CodiceAtleta]
WHERE
  (
    (
      (
        [QryConteggioIscrizioniPerAtleta].[NumIscrizioni]
      ) > [NumPresenze]
    )
  )
GROUP BY
  True,
  "Atleta Presente con una gara non effettuata";
