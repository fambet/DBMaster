SELECT
  MeetingAtleti.CodSocietà AS MT,
  Società.Società AS NM,
  IIf(
    [Staffette]![Sesso] = "Z", "X", [Staffette]![Sesso]
  ) AS SX,
  Left(
    [DescCategorie]![DescCategoria],
    InStr(
      [DescCategorie]![DescCategoria],
      " "
    ) - 1
  ) AS CT,
  IIf(
    [Staffette]![Sesso] = "Z", "M", "S"
  ) AS [S/M],
  Distanze.Gara,
  Format([MinG], "00")& "'" & Format([SecG], "00")& "." & Format([CentG], "00") AS TE_gara,
  Staffette.Piazzamento AS Piazz,
  CodiceManifestazione() AS MF,
  IIf(
    [PuntiTab] > 0,
    Replace(
      CStr(
        Format([PuntiTab], "0000.00")
      ),
      ",",
      "."
    ),
    ""
  ) AS PU,
  IIf(
    [GareLocalità]![IdVasca] = 25, 1, 2
  ) AS VA,
  "I" AS RE,
  GareLocalità.TipoCrono AS CR,
  "" AS SU,
  IIf(
    [min] * 60 + [sec] > 0,
    Format([Min], "00")& "'" & Format([Sec], "00")& "." & Format([Cent], "00"),
    "."
  ) AS T_Isc,
  IIf([OnLine], "S", ".") AS OL,
  Staffette.CodiceAtleta1 AS CD1,
  [MeetingAtleti]![Cognome] & "  " & [MeetingAtleti]![Nome] AS NM1,
  MeetingAtleti.AnnoNascita AS AN1,
  MeetingAtleti.Sesso AS SX1,
  MeetingAtleti_1.CodiceAtleta AS CD2,
  [MeetingAtleti_1]![Cognome] & "  " & [MeetingAtleti_1]![Nome] AS NM2,
  MeetingAtleti_1.AnnoNascita AS AN2,
  MeetingAtleti_1.Sesso AS SX2,
  MeetingAtleti_2.CodiceAtleta AS CD3,
  [MeetingAtleti_2]![Cognome] & "  " & [MeetingAtleti_2]![Nome] AS NM3,
  MeetingAtleti_2.AnnoNascita AS AN3,
  MeetingAtleti_2.Sesso AS SX3,
  MeetingAtleti_3.CodiceAtleta AS CD4,
  [MeetingAtleti_3]![Cognome] & "  " & [MeetingAtleti_3]![Nome] AS NM4,
  MeetingAtleti_3.AnnoNascita AS AN4,
  MeetingAtleti_3.Sesso AS SX4
FROM
  MeetingAtleti
  INNER JOIN (
    (
      Località
      INNER JOIN LocalitàTurni ON Località.IdLocalità = LocalitàTurni.IdLocalità
    )
    INNER JOIN (
      DescCategorie
      INNER JOIN (
        Distanze
        INNER JOIN (
          GareLocalità
          INNER JOIN (
            (
              (
                (
                  Staffette
                  INNER JOIN Società ON Staffette.CodSocietà = Società.CodSocietà
                )
                INNER JOIN MeetingAtleti AS MeetingAtleti_1 ON Staffette.CodiceAtleta2 = MeetingAtleti_1.CodiceAtleta
              )
              INNER JOIN MeetingAtleti AS MeetingAtleti_2 ON Staffette.CodiceAtleta3 = MeetingAtleti_2.CodiceAtleta
            )
            INNER JOIN MeetingAtleti AS MeetingAtleti_3 ON Staffette.CodiceAtleta4 = MeetingAtleti_3.CodiceAtleta
          ) ON GareLocalità.IdGaraLocalità = Staffette.IdGaraLocalità
        ) ON Distanze.IdGara = GareLocalità.IdGara
      ) ON DescCategorie.Categoria = Staffette.CategoriaStaffetta
    ) ON (
      LocalitàTurni.IdLocalità = GareLocalità.IdLocalità
    )
    AND (
      LocalitàTurni.Turno = GareLocalità.Turno
    )
  ) ON MeetingAtleti.CodiceAtleta = Staffette.CodiceAtleta1
WHERE
  (
    (
      (Staffette.Piazzamento) <> 99
    )
    AND (
      (
        IIf(
          [PuntiTab] > 0,
          Replace(
            CStr(
              Format([PuntiTab], "0000.00")
            ),
            ",",
            "."
          ),
          ""
        )
      ) <> ""
    )
    AND (
      (Staffette.EsitoGara) = 1
    )
    AND (
      (Località.IdLocalità) = [Forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    )
  );
