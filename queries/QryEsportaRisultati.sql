SELECT
  QryRisultati.DataI,
  Format([Località], ">") AS LocalitàTxt,
  QryRisultati.IdGaraLocalità,
  QryRisultati.IdGara AS Gara,
  [QryRisultati]![DescGara] & " " & IIf(
    [DescSesso] <> "Mista", [DescSesso],
    ""
  ) AS DescGara,
  QryRisultati.PiazzamentoTxt AS Piazzamento,
  QryRisultati.CodiceAtleta,
  Left(
    Format([Atleta], ">"),
    25
  ) AS AtletaTxt,
  QryRisultati.AnnoNascita,
  Format(QryRisultati.Sesso, ">") AS SessoTxt,
  QryRisultati.Categoria,
  Left(QryRisultati.DescCategoria, 4) AS DescCategoria,
  Format(
    Mid([Società], 1, 25),
    ">"
  ) AS NomeSocietà,
  QryRisultati.TempoGaraTxt,
  QryRisultati.TempoGara,
  QryRisultati.GaraAustraliana,
  QryRisultati.Punteggio,
  QryRisultati.Punteggio2,
  QryRisultati.PunteggioTxt,
  QryRisultati.PuntiTab AS Punti_Tabellari,
  "" AS Atleta1,
  "" AS TempoFrazione1,
  "" AS Atleta2,
  "" AS TempoFrazione2,
  "" AS Atleta3,
  "" AS TempoFrazione3,
  "" AS Atleta4,
  "" AS TempoFrazione4,
  QryRisultati.Staffetta,
  QryRisultati.Regione,
  QryRisultati.DescPrimatoTxt,
  QryRisultati.PrimatoCat,
  QryRisultati.Nazione,
  QryRisultati.Straniera,
  QryRisultati.GaraValida,
  QryRisultati.PuntiTabTxt,
  QryRisultati.EsitoGara,
  Distanze.CodiceFin AS CodiceGara,
  QryRisultati.CodSocietà,
  QryRisultati.TrasferimentoFin
FROM
  QryRisultati
  INNER JOIN Distanze ON QryRisultati.IdGara = Distanze.IdGara
WHERE
  (
    (
      (QryRisultati.EsitoGara) <> 2
    )
    AND (
      (QryRisultati.IdLocalità) = [Forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    )
    AND (
      (QryRisultati.Livello) <> "f"
    )
  )
ORDER BY
  QryRisultati.IdGaraLocalità;
UNION
SELECT
  ALL MeetingStaffette.DataI,
  Format([Località], ">") AS LocalitàTxt,
  MeetingStaffette.IdGaraLocalità,
  MeetingStaffette.Gara,
  [DescStaffetta] & " " & [DescSesso] AS DescGara,
  MeetingStaffette.PiazzamentoTxt AS Piazzamento,
  MeetingStaffette.CodSocietà AS CodiceAtleta,
  "" AS AtletaTxt,
  "" AS AnnoNascita,
  Format([MeetingStaffette].[Sesso], ">") AS SessoTxt,
  MeetingStaffette.CategoriaStaffetta AS Categoria,
  IIf(
    Len(
      [MeetingStaffette]![DescCategoria2]
    ) > 2,
    [MeetingStaffette]![DescCategoria],
    [MeetingStaffette]![CategoriaStaffetta] & " (" & [MeetingStaffette]![DescCategoria2] & ")"
  ) AS DescCategoria,
  Format(
    Mid([Società], 1, 25),
    ">"
  ) AS NomeSocietà,
  IIf(
    [TempoStaffetta] > 0,
    Format([MinG], "00\.")& Format([SecG], "00\.")& Format([CentG], "00"),
    ""
  ) AS TempoGaraTxt,
  MeetingStaffette.TempoStaffetta AS TempoGara,
  "" AS GaraAustraliana,
  MeetingStaffette.Punteggio,
  MeetingStaffette.Punteggio2,
  MeetingStaffette.PunteggioTxt,
  0 AS Punti_Tabellari,
  Left([MeetingAtleti].[Atleta], 22) AS Atleta1,
  Format([MinG1], "00")& " " & Format([SecG1], "00")& " " & Format([CentG1], "00")& " " AS TempoFrazione1,
  Left([MeetingAtleti_1].[Atleta], 22) AS Atleta2,
  Format([MinG2], "00")& " " & Format([SecG2], "00")& " " & Format([CentG2], "00")& " " AS TempoFrazione2,
  Left([MeetingAtleti_2].[Atleta], 22) AS Atleta3,
  Format([MinG3], "00")& " " & Format([SecG3], "00")& " " & Format([CentG3], "00")& " " AS TempoFrazione3,
  Left([MeetingAtleti_3].[Atleta], 22) AS Atleta4,
  Format([MinG4], "00")& " " & Format([SecG4], "00")& " " & Format([CentG4], "00")& " " AS TempoFrazione4,
  Yes AS Stafetta,
  MeetingStaffette.Regione,
  MeetingStaffette.DescPrimatoTxt,
  "" AS PrimatoCat,
  MeetingStaffette.Nazione,
  MeetingStaffette.Straniera,
  MeetingStaffette.Valida AS GaraValida,
  MeetingStaffette.PuntiTabTxt,
  MeetingStaffette.EsitoGara,
  MeetingStaffette.CodiceFin AS CodiceGara,
  MeetingStaffette.CodSocietà,
  MeetingStaffette.TrasferimentoFin
FROM
  (
    (
      (
        (
          MeetingStaffette
          INNER JOIN MeetingAtleti ON MeetingStaffette.CodiceAtleta1 = MeetingAtleti.CodiceAtleta
        )
        INNER JOIN MeetingAtleti AS MeetingAtleti_1 ON MeetingStaffette.CodiceAtleta2 = MeetingAtleti_1.CodiceAtleta
      )
      INNER JOIN MeetingAtleti AS MeetingAtleti_2 ON MeetingStaffette.CodiceAtleta3 = MeetingAtleti_2.CodiceAtleta
    )
    INNER JOIN MeetingAtleti AS MeetingAtleti_3 ON MeetingStaffette.CodiceAtleta4 = MeetingAtleti_3.CodiceAtleta
  )
  INNER JOIN Distanze ON MeetingStaffette.IdGara = Distanze.IdGara
WHERE
  (
    (
      (MeetingStaffette.EsitoGara) <> 2
    )
  );
