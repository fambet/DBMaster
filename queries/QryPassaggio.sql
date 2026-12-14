PARAMETERS [idgaralocalitàImp] Long,
[codiceatletaimp] Text (255);
SELECT
  Passaggi.*,
  "-" & IIf(
    [Distanza] < 25, "", [Distanza] & "m"
  )& [tempo] & "(" & IIf(
    [Distanza] < 25, [DescPassaggiAustraliana]![DescPassaggio],
    [Parziale]
  )& ")" AS Passaggio
FROM
  (
    GareLocalità
    INNER JOIN Passaggi ON GareLocalità.IdGaraLocalità = Passaggi.IdGaraLocalità
  )
  LEFT JOIN DescPassaggiAustraliana ON (
    Passaggi.IdGaraLocalità = DescPassaggiAustraliana.IdGaraLocalità
  )
  AND (
    Passaggi.Distanza = DescPassaggiAustraliana.NumPassaggio
  )
WHERE
  (
    (
      (GareLocalità.IdGaraLocalità) = [IdGaraLocalitàImp]
    )
    AND (
      (Passaggi.CodiceAtleta) = [CodiceAtletaImp]
    )
  )
ORDER BY
  Passaggi.Distanza;
