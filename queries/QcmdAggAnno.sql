UPDATE
  ImportaIscrizioni
SET
  ImportaIscrizioni.Anno = [anno] + 1900
WHERE
  (
    (
      (ImportaIscrizioni.Anno) < 99
    )
  );
