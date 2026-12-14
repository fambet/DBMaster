SELECT
  MeetingStaffette.CodSocietà,
  Count(MeetingStaffette.Registrazione) AS StaffetteIscritte INTO StaffetteIscritte
FROM
  MeetingStaffette
GROUP BY
  MeetingStaffette.CodSocietà;
