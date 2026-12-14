SELECT DISTINCT
  GareLocalità.Turno,
  GareLocalità.GaraNum,
  GareLocalità.IdGaraLocalità,
  [Distanze]![Descrizione] & IIf(
    [Sesso]![Sesso] <> "z", " " & [DescSesso],
    ""
  ) AS DescGara
FROM
  Distanze
  INNER JOIN (
    (
      GareLocalità
      INNER JOIN Sesso ON GareLocalità.Sesso = Sesso.Sesso
    )
    INNER JOIN MeetingIscrizioni ON GareLocalità.IdGaraLocalità = MeetingIscrizioni.IdGaraLocalità
  ) ON Distanze.IdGara = GareLocalità.IdGara
WHERE
  (
    (
      (GareLocalità.IdLocalità) = [forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    )
  )
GROUP BY
  GareLocalità.Turno,
  GareLocalità.GaraNum,
  GareLocalità.IdGaraLocalità,
  [Distanze]![Descrizione] & IIf(
    [Sesso]![Sesso] <> "z", " " & [DescSesso],
    ""
  ),
  GareLocalità.Id,
  Distanze.Staffetta
HAVING
  (
    (
      (GareLocalità.Turno) = [Forms]![ImpostaLocalitàmeeting]![Turno]
    )
    AND (
      (Distanze.Staffetta) = No
    )
  )
ORDER BY
  GareLocalità.Turno,
  GareLocalità.GaraNum,
  GareLocalità.IdGaraLocalità;
UNION
SELECT
  0 AS Turno,
  0 AS GaraNum,
  0 AS IdgaraLocalità,
  "" AS DescGara
FROM
  GareLocalità;
