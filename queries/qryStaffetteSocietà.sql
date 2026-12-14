SELECT
  True AS FineGruppo,
  MeetingStaffette.CodSocietà,
  MeetingStaffette.Società,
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
  MeetingStaffette.CodSocietà,
  MeetingStaffette.Società,
  "Staffette Disputate";
