SELECT
  TempoBaseStaffette.TempoBase
FROM
  TempoBaseStaffette
WHERE
  (
    (
      (TempoBaseStaffette.IdVasca) = [VascaImp]
    )
    AND (
      (TempoBaseStaffette.Sesso) = [sessoImp]
    )
    AND (
      (TempoBaseStaffette.Gara) = [GaraImp]
    )
    AND (
      (TempoBaseStaffette.IdCategoria) = [CategoriaImp]
    )
  );
