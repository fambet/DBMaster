SELECT
  "" AS CodiceAtleta,
  [MeetingAtleti]![Cognome] & "  " & [MeetingAtleti]![Nome] AS Atleta,
  "" AS AnnoNascita,
  Staffette.Sesso,
  DescCategorie.DescCategoria AS Categoria,
  MeetingAtleti.CodSocietà AS CodSocieta,
  Società.Società AS Societa,
  GareLocalità.IdGara AS Gara,
  Format([MinG], "00")& "'" & Format([SecG], "00")& "." & Format([CentG], "00") AS TempoGara,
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
  ) AS Punteggio,
  Staffette.Piazzamento,
  IIf(
    [min] * 60 + [sec] > 0,
    Format([Min], "00")& "'" & Format([Sec], "00")& "." & Format([Cent], "00"),
    "."
  ) AS TempoIscrizione,
  "." AS FalgIscrizione,
  Località.Località AS Localita,
  LocalitàTurni.DataI AS DataGara,
  Località.IdVasca AS Vasca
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
        GareLocalità
        INNER JOIN (
          Staffette
          INNER JOIN Società ON Staffette.CodSocietà = Società.CodSocietà
        ) ON GareLocalità.IdGaraLocalità = Staffette.IdGaraLocalità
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
      (Staffette.EsitoGara) = 1
    )
    AND (
      (Località.IdLocalità) = [Forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    )
  );
