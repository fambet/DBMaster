INSERT INTO Staffette_ClassificaSocieta_Appoggio_SoloGara (
  IdGaraLocalità, CodSocietà, Sesso,
  CategoriaStaffetta, TempoStaffetta,
  Registrazione
)
SELECT
  Staffette.IdGaraLocalità,
  Staffette.CodSocietà,
  Staffette.Sesso,
  Staffette.CategoriaStaffetta,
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
  Staffette.Punteggio DESC,
  Staffette.Sesso,
  Staffette.CategoriaStaffetta,
  Staffette.TempoStaffetta;
