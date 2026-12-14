INSERT INTO Staffette_Duplicate_AzzeraPunteggi (
  IdGaraLocalità, CodSocietà, CategoriaStaffetta,
  Sesso, TempoStaffetta, Registrazione
)
SELECT
  Staffette.IdGaraLocalità,
  Staffette.CodSocietà,
  Staffette.CategoriaStaffetta,
  Staffette.Sesso,
  Staffette.TempoStaffetta,
  Staffette.Registrazione
FROM
  GareLocalità
  INNER JOIN Staffette ON GareLocalità.IdGaraLocalità = Staffette.IdGaraLocalità
WHERE
  (
    (
      (GareLocalità.IdLocalità) = [forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    )
    AND (
      (Staffette.EsitoGara) = 1
    )
    AND (
      (Staffette.Valida) = True
    )
  )
ORDER BY
  Staffette.CodSocietà,
  Staffette.CategoriaStaffetta,
  Staffette.Sesso,
  Staffette.TempoStaffetta;
