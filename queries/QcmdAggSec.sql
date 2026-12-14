UPDATE
  ImportaIscrizioni
SET
  ImportaIscrizioni.Sec = 0
WHERE
  (
    (
      (ImportaIscrizioni.Sec) Is Null
    )
  );
