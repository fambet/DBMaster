INSERT INTO NumGarePerMedia (
  IdLocalità, CodSocietà, GareDisputate
)
SELECT
  ClassificaSocietaTemp.IdLocalità,
  ClassificaSocietaTemp.CodSocietà,
  Count(
    ClassificaSocietaTemp.CodiceAtleta
  ) AS GareDisputate
FROM
  ClassificaSocietaTemp
GROUP BY
  ClassificaSocietaTemp.IdLocalità,
  ClassificaSocietaTemp.CodSocietà;
