UPDATE
  EsportazioneCSV
SET
  EsportazioneCSV.Piazzamento = 0
WHERE
  (
    (
      (EsportazioneCSV.Status) <> "_"
    )
  );
