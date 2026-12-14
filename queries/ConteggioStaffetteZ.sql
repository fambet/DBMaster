SELECT
  MeetingStaffette.CodSocietà,
  MeetingStaffette.Turno,
  Count(MeetingStaffette.Registrazione) AS NumGare INTO StaffetteZ
FROM
  MeetingStaffette
WHERE
  (
    (
      (MeetingStaffette.Sesso) = "Z"
    )
  )
GROUP BY
  MeetingStaffette.CodSocietà,
  MeetingStaffette.Turno;
