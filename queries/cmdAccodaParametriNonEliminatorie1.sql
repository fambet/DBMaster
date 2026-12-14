INSERT INTO ParametriSerie (
  IdgaraLocalità, Livello, Decrescente,
  NumPartenti, DueAtletiCorsia, NumIscritti,
  NumSerie, Avanzi, AvanziCorretto,
  LimiteInferiore, LimiteInferiore2
)
SELECT
  GareLocalità.IdGaraLocalità,
  GareLocalità.Livello,
  Distanze.Decrescente,
  [GareLocalità]![Corsie] AS NumCorsie,
  GareLocalità.DueAtletiCorsia,
  Max(
    MeetingIscrizioni.OrdineTempoIscrizione
  ) AS NumIscritti,
  IIf(
    [DueAtletiCorsia],
    - Int(
      - [NumIscritti] /([NumCorsie] * 2)
    ),
    - Int(- [NumIscritti] / [NumCorsie])
  ) AS NumSerie,
  IIf(
    [DueAtletiCorsia],
    [NumIscritti] Mod ([NumCorsie] * 2),
    [NumIscritti] Mod [NumCorsie]
  ) AS Avanzi,
  IIf(
    [Avanzi] > 0,
    IIf([Avanzi] > 2, [Avanzi], 3),
    0
  ) AS AvanziCorretto,
  [NumIscritti] - [AvanziCorretto] AS LimiteInferiore,
  IIf(
    [Avanzi] < 3,
    [LimiteInferiore] -([numCorsie] - 3),
    [LimiteInferiore] - 1
  ) AS LimiteInferiore2
FROM
  Distanze
  INNER JOIN (
    (
      GareLocalità
      INNER JOIN StampaProgramma ON GareLocalità.IdGaraLocalità = StampaProgramma.IdGaraLocalità
    )
    INNER JOIN (
      MeetingIscrizioni
      INNER JOIN MeetingAtleti ON MeetingIscrizioni.CodiceAtleta = MeetingAtleti.CodiceAtleta
    ) ON GareLocalità.IdGaraLocalità = MeetingIscrizioni.IdGaraLocalità
  ) ON Distanze.IdGara = GareLocalità.IdGara
WHERE
  (
    (
      (GareLocalità.IdLocalità) = [forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    )
    AND (
      (MeetingIscrizioni.GaraAssente) = False
      AND MeetingIscrizioni.AssenzaOnLine = False
    )
  )
GROUP BY
  GareLocalità.IdGaraLocalità,
  GareLocalità.Livello,
  Distanze.Decrescente,
  [GareLocalità]![Corsie],
  GareLocalità.DueAtletiCorsia
HAVING
  (
    (
      (GareLocalità.Livello) = "d"
    )
  );
