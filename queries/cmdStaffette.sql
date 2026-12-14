INSERT INTO StatisticaTxt (FineGruppo, Valore, Descrizione)
SELECT
  True AS FineGruppo,
  Count(MeetingStaffette.Registrazione) AS Valore,
  "Staffette Disputate" AS Descrizione
FROM
  MeetingStaffette
WHERE
  (
    (
      (MeetingStaffette.EsitoGara) <> 2
    )
  )
GROUP BY
  True,
  "Staffette Disputate";
