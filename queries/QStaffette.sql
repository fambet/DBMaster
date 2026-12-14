SELECT DISTINCTROW
  Staffette.Sesso,
  Staffette.CategoriaStaffetta,
  Staffette.TempoStaffetta,
  Staffette.Piazzamento,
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
    AND (
      (Società.Regione) = IIf(
        [Località]![TipoCampionato] <> 1,
        [Società]![Regione], [forms]![Parametri]![Regione]
      )
    )
  )
ORDER BY
  Staffette.Sesso,
  Staffette.CategoriaStaffetta,
  Staffette.TempoStaffetta;
