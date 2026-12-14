INSERT INTO StaffetteResetRecordAnomali (
  IdGaraLocalità, CategoriaStaffetta
)
SELECT
  MeetingStaffette.IdGaraLocalità,
  MeetingStaffette.CategoriaStaffetta
FROM
  MeetingStaffette
WHERE
  (
    (
      (MeetingStaffette.Piazzamento) = 1
    )
    AND (
      (MeetingStaffette.Primato) > 0
    )
  )
GROUP BY
  MeetingStaffette.IdGaraLocalità,
  MeetingStaffette.CategoriaStaffetta;
