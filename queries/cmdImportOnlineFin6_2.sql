UPDATE
  ImportaIscrizioni
  INNER JOIN Distanze ON ImportaIscrizioni.Gara = Distanze.IdGara
SET
  ImportaIscrizioni.Staffetta = True
WHERE
  (
    (
      (Distanze.Staffetta) = True
    )
  );
