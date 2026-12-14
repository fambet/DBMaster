SELECT
  GareLocalità.Turno,
  Staffette.IdGaraLocalità,
  Staffette.Registrazione,
  Format(
    Int([Passaggio1] / 60),
    "00"
  )& " " & Format(
    Int([Passaggio1]) Mod 60,
    "00"
  )& " " & Format(
    Format(
      [Passaggio1] - Int([Passaggio1]),
      "#.00"
    ) * 100,
    "00"
  ) AS TempoGaraTxt1,
  IIf(
    [Passaggio2] > 0
    And [Passaggio1] > 0,
    Format(
      Int(
        ([Passaggio2] - [Passaggio1]) / 60
      ),
      "00"
    )& " " & Format(
      Int(
        ([Passaggio2] - [Passaggio1])
      ) Mod 60,
      "00"
    )& " " & Format(
      Format(
        ([Passaggio2] - [Passaggio1]) - Int([Passaggio2] - [passaggio1]),
        "#.00"
      ) * 100,
      "00"
    ),
    ""
  ) AS TempoGaraTxt2,
  IIf(
    [Passaggio3] > 0
    And [Passaggio2] > 0,
    Format(
      Int(
        ([Passaggio3] - [Passaggio2]) / 60
      ),
      "00"
    )& " " & Format(
      Int(
        ([Passaggio3] - [Passaggio2])
      ) Mod 60,
      "00"
    )& " " & Format(
      Format(
        ([Passaggio3] - [Passaggio2]) - Int([Passaggio3] - [passaggio2]),
        "#.00"
      ) * 100,
      "00"
    ),
    ""
  ) AS TempoGaraTxt3,
  IIf(
    [Tempostaffetta] > 0
    And [Passaggio3] > 0,
    Format(
      Int(
        ([Tempostaffetta] - [Passaggio3]) / 60
      ),
      "00"
    )& " " & Format(
      Int(
        ([Tempostaffetta] - [Passaggio3])
      ) Mod 60,
      "00"
    )& " " & Format(
      Format(
        ([Tempostaffetta] - [Passaggio3]) - Int([Tempostaffetta] - [passaggio3]),
        "#.00"
      ) * 100,
      "00"
    ),
    ""
  ) AS TempoGaraTxt4,
  IIf(
    [Staffette]![CodiceAtleta1] = "000000"
    And [Staffette]![CodiceAtleta2] = "000000"
    And [Staffette]![CodiceAtleta3] = "000000"
    And [Staffette]![CodiceAtleta4] = "000000",
    [Staffette]![DescStaffettone],
    [MeetingAtleti]![Atleta] & IIf(
      [Passaggio1] > 0,
      " (" & IIf(
        [staffette]![squalificaatleta1],
        "squal.)", [tempogaratxt1] & ")"
      ),
      ""
    )& " - " & [MeetingAtleti_1]![Atleta] & IIf(
      [Passaggio2] > 0,
      " (" & IIf(
        [staffette]![squalificaatleta2],
        "squal.)", [tempogaratxt2] & ")"
      ),
      ""
    )& " - " & [MeetingAtleti_2]![Atleta] & IIf(
      [Passaggio3] > 0,
      " (" & IIf(
        [staffette]![squalificaatleta3],
        "squal.)", [tempogaratxt3] & ")"
      ),
      ""
    )& " - " & [MeetingAtleti_3]![Atleta] & IIf(
      [TempoStaffetta] > 0,
      " (" & IIf(
        [staffette]![squalificaatleta4],
        "squal.)", [tempogaratxt4] & ")"
      ),
      ""
    )
  ) AS Descrizione,
  IIf(
    [Staffette]![CodiceAtleta1] = "000000",
    [Staffette]![DescStaffettone],
    [MeetingAtleti]![Cognome] & "_" & Left([MeetingAtleti]![Nome], 1)& IIf(
      [Passaggio1] > 0,
      "(" & IIf(
        [staffette]![squalificaatleta1],
        "squal.)", [tempogaratxt1] & ")"
      ),
      ""
    )& "-" & [MeetingAtleti_1]![Cognome] & "_" & Left([MeetingAtleti_1]![Nome], 1)& IIf(
      [Passaggio2] > 0,
      "(" & IIf(
        [staffette]![squalificaatleta2],
        "squal.)", [tempogaratxt2] & ")"
      ),
      ""
    )& "-" & [MeetingAtleti_2]![Cognome] & "_" & Left([MeetingAtleti_2]![Nome], 1)& IIf(
      [Passaggio3] > 0,
      "(" & IIf(
        [staffette]![squalificaatleta3],
        "squal.)", [tempogaratxt3] & ")"
      ),
      ""
    )& "-" & [MeetingAtleti_3]![Cognome] & "_" & Left([MeetingAtleti_3]![Nome], 1)& IIf(
      [TempoStaffetta] > 0,
      "(" & IIf(
        [staffette]![squalificaatleta4],
        "squal.)", [tempogaratxt4] & ")"
      ),
      ""
    )
  ) AS DescRido INTO Temp_StaffettaRigaAtleti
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
      (GareLocalità.IdLocalità) = [forms]![LocalitàDati]![IdLocalità]
    )
  );
