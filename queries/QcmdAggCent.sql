UPDATE
  ImportaIscrizioni
SET
  ImportaIscrizioni.Cent = 0
WHERE
  (
    (
      (ImportaIscrizioni.Cent) Is Null
    )
  );
