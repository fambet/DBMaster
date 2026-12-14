UPDATE
  (
    ImportaIscrizioni
    INNER JOIN Distanze ON ImportaIscrizioni.Gara = Distanze.IdGara
  )
  LEFT JOIN DescCategorie ON ImportaIscrizioni.Atleta = DescCategorie.DescCategoria2
SET
  ImportaIscrizioni.Staffetta = True,
  ImportaIscrizioni.Categoria = IIf(
    [DescCategorie]![Categoria] <> "",
    [DescCategorie]![Categoria], [ImportaIscrizioni]![Categoria]
  )
WHERE
  (
    (
      (Distanze.Staffetta) = True
    )
  );
