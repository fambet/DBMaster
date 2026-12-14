UPDATE
  Distanze
  INNER JOIN (
    TempiProgressiviCronologicoBatterie
    INNER JOIN GareLocalità ON TempiProgressiviCronologicoBatterie.IdGaraLocalità = GareLocalità.IdgaraLocalità
  ) ON Distanze.IdGara = GareLocalità.IdGara
SET
  TempiProgressiviCronologicoBatterie.DurataCronologico = [DurataCronologico] +(
    IIf(
      [Distanze]![metri] = 25,
      60,
      IIf(
        [Distanze]![metri] = 50,
        60,
        IIf(
          [Distanze]![metri] = 100,
          120,
          IIf(
            [Distanze]![metri] = 200,
            180,
            IIf(
              [Distanze]![Metri] = 400,
              360,
              IIf(
                [Distanze]![Metri] = 800,
                600,
                IIf([Distanze]![Metri] = 1500, 1200)
              )
            )
          )
        )
      )
    )
  ) / 86400
WHERE
  (
    (
      (GareLocalità.IdLocalità) = [forms]![LocalitàDati]![IdLocalità]
    )
    AND (
      (
        TempiProgressiviCronologicoBatterie.TempoIscrizione
      ) = "00.00.00"
    )
  )
  OR (
    (
      (GareLocalità.IdLocalità) = [forms]![LocalitàDati]![IdLocalità]
    )
    AND (
      (
        TempiProgressiviCronologicoBatterie.TempoIscrizione
      ) = "0"
    )
  );
