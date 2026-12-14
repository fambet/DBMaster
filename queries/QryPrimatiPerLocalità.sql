SELECT
  PrimatiPerLocalita.*,
  GareLocalità.Turno,
  GareLocalità.GaraNum
FROM
  PrimatiPerLocalita
  INNER JOIN GareLocalità ON (
    PrimatiPerLocalita.IdGara = GareLocalità.IdGara
  )
  AND (
    PrimatiPerLocalita.SessoGara = GareLocalità.Sesso
  )
  AND (
    PrimatiPerLocalita.IdLocalità = GareLocalità.IdLocalità
  )
WHERE
  (
    (
      (PrimatiPerLocalita.IdLocalità) = [forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    )
  )
ORDER BY
  GareLocalità.Turno,
  GareLocalità.GaraNum;
