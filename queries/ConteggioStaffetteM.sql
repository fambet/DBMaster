SELECT
  MeetingStaffette.CodSocietà,
  MeetingStaffette.Turno,
  Count(MeetingStaffette.Registrazione) AS NumGare INTO StaffetteM
FROM
  MeetingStaffette
WHERE
  (
    (
      (MeetingStaffette.Sesso) = "M"
    )
  )
GROUP BY
  MeetingStaffette.CodSocietà,
  MeetingStaffette.Turno;
