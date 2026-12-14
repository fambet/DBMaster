INSERT INTO NumProveStagionale (CodSocietà, NumProve)
SELECT
  SocietaPerLocalita.CodSocietà,
  Count(SocietaPerLocalita.IdLocalità) AS NumProve
FROM
  SocietaPerLocalita
GROUP BY
  SocietaPerLocalita.CodSocietà;
