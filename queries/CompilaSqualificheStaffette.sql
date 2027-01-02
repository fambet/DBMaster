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
    AND (
      (MeetingStaffette.CodiceSqualifica) <> 9
    )
  )
GROUP BY
  MeetingStaffette.IdGara;
