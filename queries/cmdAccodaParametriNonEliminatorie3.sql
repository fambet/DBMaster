INSERT INTO ParametriSerie (
  IdgaraLocalità, GruppoEta, Livello,
  Decrescente, NumPartenti, NumIscritti,
  NumSerie, Avanzi, AvanziCorretto,
  LimiteInferiore, LimiteInferiore2,
  Limite
)
SELECT
  GareLocalità.IdgaraLocalità,
  0 AS GruppoEtà,
  GareLocalità.Livello,
  Distanze.Decrescente,
  GareLocalità.Corsie,
  Count(Staffette.Registrazione) AS NumIscritti,
  - Int(
    - [NumIscritti] / [GareLocalità]![Corsie]
  ) AS NumSerie,
  [NumIscritti] Mod [GareLocalità]![Corsie] AS Avanzi,
  IIf(
    [Avanzi] > 0,
    IIf([Avanzi] > 2, [Avanzi], 3),
    0
  ) AS AvanziCorretto,
  [NumIscritti] - IIf(
    [AvanziCorretto] > 0, [AvanziCorretto] - 1,
    0
  ) AS LimiteInferiore,
  IIf(
    [Avanzi] < 3,
    [LimiteInferiore] -([Corsie] - 3),
    [LimiteInferiore] - 1
  ) AS LimiteInferiore2,
  [NumIscritti] - [AvanziCorretto] + 1 AS Limite
FROM
  Distanze
  INNER JOIN (
    (
      GareLocalità
      INNER JOIN StampaProgramma ON GareLocalità.IdgaraLocalità = StampaProgramma.IdGaraLocalità
    )
    INNER JOIN Staffette ON GareLocalità.IdgaraLocalità = Staffette.IdGaraLocalità
  ) ON Distanze.IdGara = GareLocalità.IdGara
WHERE
  (
    (
      (GareLocalità.IdLocalità) = [forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    )
    AND (
      (Staffette.GaraAssente) = False
      AND Staffette.AssenzaOnLine = False
    )
  )
GROUP BY
  GareLocalità.IdgaraLocalità,
  0,
  GareLocalità.Livello,
  Distanze.Decrescente,
  GareLocalità.Corsie
HAVING
  (
    (
      (GareLocalità.Livello) = "d"
    )
  );
