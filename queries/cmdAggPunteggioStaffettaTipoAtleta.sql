UPDATE
  DescCategorie
  INNER JOIN (
    GareLocalità
    INNER JOIN Staffette ON GareLocalità.IdGaraLocalità = Staffette.IdGaraLocalità
  ) ON DescCategorie.Categoria = Staffette.CategoriaStaffetta
SET
  Staffette.Punteggio = 0
WHERE
  (
    (
      (GareLocalità.IdLocalità) = [forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    )
    AND (
      (DescCategorie.TipoAtleta) = [TipoAtletaImp]
    )
  );
