SELECT DISTINCTROW
  Staffette.Sesso,
  Staffette.TempoStaffetta AS TempoGara,
  Staffette.PiazzAss,
  Staffette.Punteggio,
  GareLocalità.Id,
  Staffette.IdGaraLocalità
FROM
  Società
  INNER JOIN (
    (
      GareLocalità
      INNER JOIN Località ON GareLocalità.IdLocalità = Località.IdLocalità
    )
    INNER JOIN Staffette ON GareLocalità.IdGaraLocalità = Staffette.IdGaraLocalità
  ) ON Società.CodSocietà = Staffette.CodSocietà
WHERE
  (
    (
      (GareLocalità.Id) = [GaraImp]
    )
    AND (
      (Staffette.EsitoGara) = 1
    )
    AND (
      (Staffette.Valida) = Yes
    )
  )
ORDER BY
  Staffette.Sesso,
  Staffette.TempoStaffetta;
