UPDATE
  ImportaIscrizioni
SET
  ImportaIscrizioni.Min = 0
WHERE
  (
    (
      (ImportaIscrizioni.Min) Is Null
    )
  );
