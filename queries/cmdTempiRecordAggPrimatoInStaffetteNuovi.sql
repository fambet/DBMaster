UPDATE
  DescCategorie
  INNER JOIN (
    GareLocalità
    INNER JOIN Staffette ON GareLocalità.IdGaraLocalità = Staffette.IdGaraLocalità
  ) ON DescCategorie.Categoria = Staffette.CategoriaStaffetta
SET
  Staffette.Primato = 4,
  Staffette.PrimatoCat = [Staffette]![CategoriaStaffetta],
  Staffette.PrimatoPrec = 0
WHERE
  (
    (
      (GareLocalità.IdLocalità) = [forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    )
    AND (
      (Staffette.IdRecord) Is Null
      Or (Staffette.IdRecord) = 0
    )
    AND (
      (Staffette.Piazzamento) = 1
    )
    AND (
      (Staffette.Valida) = True
    )
    AND (
      (Staffette.EsitoGara) = 1
    )
    AND (
      (DescCategorie.TipoAtleta) = "M"
    )
  );
