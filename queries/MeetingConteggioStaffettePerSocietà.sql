SELECT
  MeetingStaffette.CodSocietà,
  Count(MeetingStaffette.CodSocietà) AS NumGare
FROM
  MeetingStaffette
WHERE
  (
    (
      (MeetingStaffette.IdLocalità) = [Forms]![ImpostaLocalitàmeeting]![CercaLocalità]
    )
  )
GROUP BY
  MeetingStaffette.CodSocietà;
