SELECT
  GareLocalità.Id,
  GareLocalità.Sesso,
  DescCategorie.TipoAtleta,
  Staffette.CategoriaStaffetta AS Categoria,
  Staffette.Piazzamento,
  Count(Staffette.CodSocietà) AS PariMerito
FROM
  DescCategorie
  INNER JOIN (
    Società
    INNER JOIN (
      (
        GareLocalità
        INNER JOIN Località ON GareLocalità.IdLocalità = Località.IdLocalità
      )
      INNER JOIN Staffette ON GareLocalità.IdGaraLocalità = Staffette.IdGaraLocalità
    ) ON Società.CodSocietà = Staffette.CodSocietà
  ) ON DescCategorie.Categoria = Staffette.CategoriaStaffetta
WHERE
  (
    (
      (Staffette.Punteggio) > 1
    )
    AND (
      (Società.Regione) = IIf(
        [Località]![TipoCampionato] <> 1,
        [Società]![Regione], "Tos"
      )
    )
  )
GROUP BY
  GareLocalità.Id,
  GareLocalità.Sesso,
  DescCategorie.TipoAtleta,
  Staffette.CategoriaStaffetta,
  Staffette.Piazzamento
HAVING
  (
    (
      (GareLocalità.Id) = [GaraImp]
    )
    AND (
      (Staffette.CategoriaStaffetta) <> "0"
    )
    AND (
      (Staffette.Piazzamento) <= [PiazzamentoImp]
    )
    AND (
      (
        Count(Staffette.CodSocietà)
      ) > 1
    )
  );
