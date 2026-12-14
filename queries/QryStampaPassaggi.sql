SELECT
  Passaggi.*,
  "-" & IIf(
    [Distanza] < 25, "", [Distanza] & "m"
  )& [tempo] & "(" & IIf(
    [Distanza] < 25, [DescPassaggiAustraliana]![DescPassaggio],
    [Parziale]
  )& ")" AS Passaggio
FROM
  GareLocalità
  INNER JOIN (
    Passaggi
    LEFT JOIN DescPassaggiAustraliana ON (
      Passaggi.IdGaraLocalità = DescPassaggiAustraliana.IdGaraLocalità
    )
    AND (
      Passaggi.Distanza = DescPassaggiAustraliana.NumPassaggio
    )
  ) ON GareLocalità.IdGaraLocalità = Passaggi.IdGaraLocalità
WHERE
  (
    (
      (GareLocalità.IdLocalità) = [forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    )
  )
ORDER BY
  Passaggi.Distanza;
