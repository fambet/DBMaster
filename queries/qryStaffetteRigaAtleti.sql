SELECT
  GareLocalità.Turno,
  Staffette.IdGaraLocalità,
  Staffette.Registrazione,
  IIf(
    [passaggio1] > 0,
    Format(
      Int([Passaggio1] / 60),
      "00"
    )& "." & Format(
      Int([Passaggio1]) -(
        Int([Passaggio1] / 60)
      ) * 60,
      "00"
    )& "." & Format(
      (
        [Passaggio1] - Int([Passaggio1])
      ) * 100,
      "00"
    ),
    ""
  ) AS TempoGaraTxt1,
  IIf(
    [passaggio2] > 0,
    Format(
      Int([Passaggio2] / 60),
      "00"
    )& "." & Format(
      Int([Passaggio2]) -(
        Int([Passaggio2] / 60)
      ) * 60,
      "00"
    )& "." & Format(
      (
        [Passaggio2] - Int([Passaggio2])
      ) * 100,
      "00"
    ),
    ""
  ) AS TempoGaraTxt2,
  IIf(
    [passaggio3] > 0,
    Format(
      Int([Passaggio3] / 60),
      "00"
    )& "." & Format(
      Int([Passaggio3]) -(
        Int([Passaggio3] / 60)
      ) * 60,
      "00"
    )& "." & Format(
      (
        [Passaggio3] - Int([Passaggio3])
      ) * 100,
      "00"
    ),
    ""
  ) AS TempoGaraTxt3,
  IIf(
    [TempoStaffetta] > 0
    And [Passaggio3] > 0,
    Format([MinG], "00\.")& Format([SecG], "00\.")& Format([CentG], "00"),
    ""
  ) AS TempoGaraTxt4,
  [MeetingAtleti]![Atleta] & IIf(
    [tempogaratxt1] <> "", " (" & [tempogaratxt1] & ")",
    ""
  )& " - " & [MeetingAtleti_1]![Atleta] & IIf(
    [tempogaratxt2] <> "", " (" & [tempogaratxt2] & ")",
    ""
  )& " - " & [MeetingAtleti_2]![Atleta] & IIf(
    [tempogaratxt3] <> "", " (" & [tempogaratxt3] & ")",
    ""
  )& " - " & [MeetingAtleti_3]![Atleta] & IIf(
    [tempogaratxt4] <> "", " (" & [tempogaratxt4] & ")",
    ""
  ) AS Descrizione
FROM
  MeetingAtleti
  INNER JOIN (
    GareLocalità
    INNER JOIN (
      (
        (
          Staffette
          INNER JOIN MeetingAtleti AS MeetingAtleti_1 ON Staffette.CodiceAtleta2 = MeetingAtleti_1.CodiceAtleta
        )
        INNER JOIN MeetingAtleti AS MeetingAtleti_2 ON Staffette.CodiceAtleta3 = MeetingAtleti_2.CodiceAtleta
      )
      INNER JOIN MeetingAtleti AS MeetingAtleti_3 ON Staffette.CodiceAtleta4 = MeetingAtleti_3.CodiceAtleta
    ) ON GareLocalità.IdGaraLocalità = Staffette.IdGaraLocalità
  ) ON MeetingAtleti.CodiceAtleta = Staffette.CodiceAtleta1
WHERE
  (
    (
      (Staffette.CodiceAtleta1) <> "000000"
    )
    AND (
      (GareLocalità.IdLocalità) = [forms]![LocalitàDati]![IdLocalità]
    )
  );
