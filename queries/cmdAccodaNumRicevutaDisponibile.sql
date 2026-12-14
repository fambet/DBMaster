INSERT INTO NumRicevuteDisponibili (NumOffset)
SELECT
  Numeri.NumOffset
FROM
  Numeri
  LEFT JOIN qryRicevuteLocalita ON Numeri.NumOffset = qryRicevuteLocalita.Progressivo
WHERE
  (
    (
      (
        qryRicevuteLocalita.Progressivo
      ) Is Null
    )
  );
