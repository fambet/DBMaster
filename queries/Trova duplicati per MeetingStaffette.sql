SELECT
  First(MeetingStaffette.IdLocalità) AS IdLocalitàCampo,
  First(MeetingStaffette.Registrazione) AS RegistrazioneCampo,
  Count(MeetingStaffette.IdLocalità) AS NumDuplicati
FROM
  MeetingStaffette
GROUP BY
  MeetingStaffette.IdLocalità,
  MeetingStaffette.Registrazione
HAVING
  (
    (
      (
        Count(MeetingStaffette.IdLocalità)
      ) > 1
    )
    AND (
      (
        Count(MeetingStaffette.Registrazione)
      ) > 1
    )
  );
