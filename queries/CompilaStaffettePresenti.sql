SELECT
  MeetingStaffette.CodSocietà,
  Count(MeetingStaffette.Registrazione) AS StaffetteEffettuate INTO StaffettePresenti
FROM
  MeetingStaffette
WHERE
  (
    (
      (MeetingStaffette.EsitoGara) <> 2
    )
  )
GROUP BY
  MeetingStaffette.CodSocietà;
