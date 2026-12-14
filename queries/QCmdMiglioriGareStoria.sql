INSERT INTO MiglioriGareStoria (Gara, CodiceAtleta, Tempo, IdGara)
SELECT
  StoricoGare.Gara,
  StoricoGare.CodiceAtleta,
  Min(StoricoGare.TempoGara) AS Tempo,
  StoricoGare.IdGara
FROM
  StoricoGare
WHERE
  (
    (
      (StoricoGare.Stagione) >= [Forms]![Inizio]![Stagione] - 2
    )
  )
GROUP BY
  StoricoGare.Gara,
  StoricoGare.CodiceAtleta,
  StoricoGare.IdGara
ORDER BY
  Min(StoricoGare.TempoGara);
