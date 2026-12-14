SELECT
  GareLocalità.IdGara,
  Staffette.CategoriaStaffetta,
  Staffette.Sesso,
  Staffette.CodSocietà,
  Staffette.ProgressivoSocietà,
  Staffette.Esportabile,
  GareLocalità.IdLocalità
FROM
  GareLocalità
  INNER JOIN Staffette ON GareLocalità.IdGaraLocalità = Staffette.IdGaraLocalità
WHERE
  (
    (
      (GareLocalità.IdLocalità) = [forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    )
    AND (
      (Staffette.GaraAssente) = False
    )
  );
