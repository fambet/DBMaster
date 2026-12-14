SELECT
  MeetingStaffette.CodSocietà,
  MeetingStaffette.Turno,
  Count(MeetingStaffette.Registrazione) AS NumGare INTO StaffetteF
FROM
  MeetingStaffette
WHERE
  (
    (
      (MeetingStaffette.Sesso) = "F"
    )
  )
GROUP BY
  MeetingStaffette.CodSocietà,
  MeetingStaffette.Turno;
