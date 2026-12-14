SELECT
  Località.Località,
  Località.DataManifestazione,
  TopTen.Società,
  TopTen.Atleta,
  TopTen.Sesso,
  TopTen.Categoria,
  TopTen.DescGara,
  TopTen.TempogaraTxt,
  TopTen.Punteggio
FROM
  TopTen
  INNER JOIN Località ON TopTen.IdLocalità = Località.IdLocalità
WHERE
  (
    (
      (TopTen.Piazzamento) < 4
    )
  )
ORDER BY
  TopTen.Sesso,
  TopTen.Punteggio DESC;
