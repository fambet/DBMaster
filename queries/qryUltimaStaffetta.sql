SELECT TOP 1
  MeetingStaffette.IdGaraLocalità,
  GareLocalità.Turno,
  GareLocalità.GaraNum
FROM
  MeetingStaffette
  INNER JOIN GareLocalità ON MeetingStaffette.IdGaraLocalità = GareLocalità.IdGaraLocalità
WHERE
  (
    (
      (MeetingStaffette.EsitoGara) <> 2
    )
    AND (
      (MeetingStaffette.Piazzamento) <> 0
      And (MeetingStaffette.Piazzamento) <> 99
    )
  )
ORDER BY
  GareLocalità.Turno DESC,
  GareLocalità.GaraNum DESC,
  GareLocalità.Turno DESC,
  GareLocalità.GaraNum DESC;
