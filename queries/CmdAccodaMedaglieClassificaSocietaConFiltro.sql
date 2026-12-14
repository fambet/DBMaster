INSERT INTO MedaglieClassificaSocieta (
  IdLocalità, CodSocietà, Oro, Argento,
  Bronzo
)
SELECT
  ClassificaSocietaTemp.IdLocalità,
  ClassificaSocietaTemp.CodSocietà,
  Sum(
    IIf(
      [ClassificaSocietaTemp].[Piazzamento] = 1,
      1, 0
    )
  ) AS Oro,
  Sum(
    IIf(
      [ClassificaSocietaTemp].[Piazzamento] = 2,
      1, 0
    )
  ) AS Argento,
  Sum(
    IIf(
      [ClassificaSocietaTemp].[Piazzamento] = 3,
      1, 0
    )
  ) AS Bronzo
FROM
  ClassificaSocietaTemp
WHERE
  (
    (
      (ClassificaSocietaTemp.Turno) <= CInt([TurnoImp])
    )
  )
GROUP BY
  ClassificaSocietaTemp.IdLocalità,
  ClassificaSocietaTemp.CodSocietà;
