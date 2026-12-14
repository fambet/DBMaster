SELECT
  [TempoBase].[TempoBase]
FROM
  TempoBase
WHERE
  (
    (
      ([TempoBase].[IdVasca]) = [VascaImp]
    )
    And (
      ([TempoBase].[Sesso]) = [sessoImp]
    )
    And (
      ([TempoBase].[Gara]) = [GaraImp]
    )
    And (
      ([TempoBase].[IdCategoria]) = [CategoriaImp]
    )
  );
