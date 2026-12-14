SELECT DISTINCTROW
  MeetingStaffette.IdGara,
  Count(MeetingStaffette.Registrazione) AS SqualificheStaff INTO SqualificheStaffette
FROM
  MeetingStaffette
WHERE
  (
    (
      (MeetingStaffette.EsitoGara) = 3
    )
  )
GROUP BY
  MeetingStaffette.IdGara;
