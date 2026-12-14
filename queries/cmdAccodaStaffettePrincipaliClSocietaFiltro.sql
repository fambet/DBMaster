INSERT INTO Staffette_ClassificaSocieta_Appoggio (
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
  INNER JOIN (
    Staffette
    LEFT JOIN Staffette_Duplicate_AzzeraPunteggi ON Staffette.Registrazione = Staffette_Duplicate_AzzeraPunteggi.Registrazione
  ) ON GareLocalità.IdGaraLocalità = Staffette.IdGaraLocalità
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
    AND (
      (
        Staffette_Duplicate_AzzeraPunteggi.Registrazione
      ) Is Null
    )
  )
ORDER BY
  Staffette.CodSocietà,
  Staffette.CategoriaStaffetta,
  Staffette.Sesso,
  Staffette.TempoStaffetta;
