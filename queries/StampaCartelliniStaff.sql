SELECT
  Località.Località,
  Località.Descrizione,
  Località.DataManifestazione AS DataI,
  Staffette.Registrazione,
  Distanze.IdGara,
  [Distanze]![Descrizione] & IIf(
    [GareLocalità]![Sesso] = "z", " (Mistafetta)",
    ""
  ) AS DescGara,
  [DescCategoria2] & "  (" & [DescCategoria] & ")" AS DescCategoriaTxt,
  Staffette.CategoriaStaffetta,
  IIf(
    [GareLocalità]![Sesso] = "z", "X",
    [GareLocalità]![Sesso]
  ) AS Sesso,
  IIf(
    ([min] + [sec] + [cent]) > 0,
    Format([Min], "00")& "." & Format([Sec], "00")& "." & Format([Cent], "00"),
    ""
  ) AS TempoIscrizioneTxt,
  Staffette.CodSocietà,
  Società.Società,
  IIf(
    [MeetingAtleti]![Atleta] <> "Staffetta",
    [MeetingAtleti]![Atleta], ""
  ) AS Atleta1,
  IIf(
    MeetingAtleti_1!Atleta <> "Staffetta",
    MeetingAtleti_1!Atleta, ""
  ) AS Atleta2,
  IIf(
    MeetingAtleti_2!Atleta <> "Staffetta",
    MeetingAtleti_2!Atleta, ""
  ) AS Atleta3,
  IIf(
    MeetingAtleti_3!Atleta <> "Staffetta",
    MeetingAtleti_3!Atleta, ""
  ) AS Atleta4,
  IIf(
    [MeetingAtleti]![AnnoNascita] > 0,
    [MeetingAtleti]![AnnoNascita],
    ""
  ) AS AnnoNascita1,
  IIf(
    MeetingAtleti_1!AnnoNascita > 0, MeetingAtleti_1!AnnoNascita,
    ""
  ) AS AnnoNascita2,
  IIf(
    MeetingAtleti_2!AnnoNascita > 0, MeetingAtleti_2!AnnoNascita,
    ""
  ) AS AnnoNascita3,
  IIf(
    MeetingAtleti_3!AnnoNascita > 0, MeetingAtleti_3!AnnoNascita,
    ""
  ) AS AnnoNascita4,
  DescCategorie.DescCategoria,
  GareLocalità.Turno,
  GareLocalità.GaraNum,
  DescCategorie.Ordinamento,
  IIf([min] = 0
  And [sec] = 0, 0, 1) AS TempoZero,
  IIf(
    Left([CodiceAtleta1], 1) = "0",
    "",
    [CodiceAtleta1]
  ) AS Codice1,
  IIf(
    Left([CodiceAtleta1], 1) = "0",
    "",
    [CodiceAtleta2]
  ) AS Codice2,
  IIf(
    Left([CodiceAtleta3], 1) = "0",
    "",
    [CodiceAtleta3]
  ) AS Codice3,
  IIf(
    Left([CodiceAtleta4], 1) = "0",
    "",
    [CodiceAtleta4]
  ) AS Codice4
FROM
  Società
  INNER JOIN (
    MeetingAtleti AS MeetingAtleti_3
    INNER JOIN (
      LocalitàTurni
      INNER JOIN (
        DescCategorie
        INNER JOIN (
          Distanze
          INNER JOIN (
            (
              Località
              INNER JOIN GareLocalità ON Località.IdLocalità = GareLocalità.IdLocalità
            )
            INNER JOIN (
              MeetingAtleti AS MeetingAtleti_2
              INNER JOIN (
                MeetingAtleti AS MeetingAtleti_1
                INNER JOIN (
                  MeetingAtleti
                  INNER JOIN Staffette ON MeetingAtleti.CodiceAtleta = Staffette.CodiceAtleta1
                ) ON MeetingAtleti_1.CodiceAtleta = Staffette.CodiceAtleta2
              ) ON MeetingAtleti_2.CodiceAtleta = Staffette.CodiceAtleta3
            ) ON GareLocalità.IdGaraLocalità = Staffette.IdGaraLocalità
          ) ON Distanze.IdGara = GareLocalità.IdGara
        ) ON DescCategorie.Categoria = Staffette.CategoriaStaffetta
      ) ON (
        LocalitàTurni.IdLocalità = GareLocalità.IdLocalità
      )
      AND (
        LocalitàTurni.Turno = GareLocalità.Turno
      )
    ) ON MeetingAtleti_3.CodiceAtleta = Staffette.CodiceAtleta4
  ) ON Società.CodSocietà = Staffette.CodSocietà
WHERE
  (
    (
      (Staffette.Registrazione) = IIf(
        [Forms]![StaffetteIscrizioni]![Cercaregistrazione] <> "",
        [Forms]![StaffetteIscrizioni]![CercaRegistrazione],
        [Staffette]![Registrazione]
      )
    )
    AND (
      (Società.Società) Like "*" & IIf(
        [Forms]![StaffetteIscrizioni]![CercaSocieta] <> "",
        [Forms]![StaffetteIscrizioni]![CercaSocieta],
        [Società]![Società]
      )& "*"
    )
    AND (
      (GareLocalità.IdLocalità) = [forms]![ImpostaLocalitàMeeting]![cercaLocalità]
    )
    AND (
      (LocalitàTurni.Turno) = IIf(
        [Forms]![StaffetteIscrizioni]![Impostaturno] <> "",
        [Forms]![StaffetteIscrizioni]![Impostaturno],
        [LocalitàTurni]![Turno]
      )
    )
    AND (
      (Staffette.IdGaraLocalità) = IIf(
        [Forms]![StaffetteIscrizioni]![Impostaturno] <> "",
        [Forms]![StaffetteIscrizioni]![IdGaraLocalitàTxt],
        [staffette]![IdGaraLocalità]
      )
    )
    AND (
      (GareLocalità.Sesso) = IIf(
        [Forms]![StaffetteIscrizioni]![ImpostaSesso] <> "",
        [Forms]![StaffetteIscrizioni]![ImpostaSesso],
        [GareLocalità]![Sesso]
      )
    )
  )
ORDER BY
  Società.Società,
  GareLocalità.Turno,
  GareLocalità.GaraNum,
  DescCategorie.Ordinamento,
  IIf([min] = 0
  And [sec] = 0, 0, 1),
  IIf(
    ([min] + [sec] + [cent]) > 0,
    Format([Min], "00")& "." & Format([Sec], "00")& "." & Format([Cent], "00"),
    ""
  ) DESC,
  Staffette.Registrazione;
