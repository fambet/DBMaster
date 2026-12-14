UPDATE
  (
    Distanze
    INNER JOIN GareLocalità ON Distanze.IdGara = GareLocalità.IdGara
  )
  INNER JOIN (
    Passaggi
    INNER JOIN Passaggi AS Passaggi_1 ON (
      Passaggi.NumPassaggio = Passaggi_1.PassaggioPost
    )
    AND (
      Passaggi.IdGaraLocalità = Passaggi_1.IdGaraLocalità
    )
    AND (
      Passaggi.CodiceAtleta = Passaggi_1.CodiceAtleta
    )
    AND (
      Passaggi.Registrazione = Passaggi_1.Registrazione
    )
  ) ON GareLocalità.IdGaraLocalità = Passaggi.IdGaraLocalità
SET
  Passaggi.Parziale = Format(
    (
      [Passaggi]![Min] * 60 + [Passaggi]![Sec] + [Passaggi]![Cent] / 100
    ) -(
      [Passaggi_1]![Min] * 60 + [Passaggi_1]![Sec] + [Passaggi_1]![Cent] / 100
    ),
    "#.00"
  )
WHERE
  (
    (
      (Passaggi.Parziale) <> Format(
        (
          [Passaggi]![Min] * 60 + [Passaggi]![Sec] + [Passaggi]![Cent] / 100
        ) -(
          [Passaggi_1]![Min] * 60 + [Passaggi_1]![Sec] + [Passaggi_1]![Cent] / 100
        ),
        "#.00"
      )
    )
    AND (
      (GareLocalità.IdLocalità) = [forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    )
    AND (
      (Distanze.Staffetta) = True
    )
    AND (
      (Passaggi.Registrazione) = [Forms]![StaffetteRisultati]![Registrazione]
    )
  );
