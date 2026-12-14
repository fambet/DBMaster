SELECT
  QryRisultati.DataI,
  Format([Località], ">") AS LocalitàTxt,
  QryRisultati.IdGaraLocalità,
  QryRisultati.IdGara AS Gara,
  [QryRisultati]![DescGara] & " " & IIf(
    [DescSesso] <> "Mista", [DescSesso],
    ""
  ) AS DescGara,
  QryRisultati.Piazzamento,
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
  IIf(
    [TempoGara] >= 3600, [OreG] & " " & [MinG] & " " & [SecG] & " " & [CentG],
    [MinG] & " " & [SecG] & " " & [CentG]
  ) AS TempoGaraTxt,
  QryRisultati.TempoGara,
  QryRisultati.GaraAustraliana,
  QryRisultati.Punteggio,
  QryRisultati.Punteggio2,
  QryRisultati.PunteggioTxt,
  QryRisultati.PuntiTab AS Punti_Tabellari,
  "" AS Atleta1,
  "" AS TempoFrazione1,
  QryRisultati.Staffetta,
  QryRisultati.Regione,
  QryRisultati.DescPrimatoTxt,
  QryRisultati.PrimatoCat,
  QryRisultati.Nazione,
  QryRisultati.Straniera,
  QryRisultati.GaraValida,
  QryRisultati.PuntiTabTxt
FROM
  QryRisultati
WHERE
  (
    (
      (QryRisultati.EsitoGara) = 1
    )
    AND (
      (QryRisultati.IdLocalità) = [Forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    )
  )
ORDER BY
  QryRisultati.IdGaraLocalità,
  QryRisultati.Piazzamento
UNION
SELECT
  ALL MeetingStaffette.DataI,
  Format([Località], ">") AS LocalitàTxt,
  MeetingStaffette.IdGaraLocalità,
  MeetingStaffette.Gara,
  [DescStaffetta] & " " & [DescSesso] AS DescGara,
  MeetingStaffette.Piazzamento,
  MeetingStaffette.CodSocietà AS CodiceAtleta,
  "" AS AtletaTxt,
  "" AS AnnoNascita,
  Format([MeetingStaffette].[Sesso], ">") AS SessoTxt,
  MeetingStaffette.CategoriaStaffetta AS Categoria,
  [MeetingStaffette]![CategoriaStaffetta] & " (" & [MeetingStaffette]![DescCategoria2] & ")" AS DescCategoria,
  Format(
    Mid([Società], 1, 25),
    ">"
  ) AS NomeSocietà,
  Format([MinG], "00")& " " & Format([SecG], "00")& " " & Format([CentG], "00")& " " AS TempoGaraTxt,
  MeetingStaffette.TempoStaffetta AS TempoGara,
  "" AS GaraAustraliana,
  MeetingStaffette.Punteggio,
  MeetingStaffette.Punteggio2,
  MeetingStaffette.PunteggioTxt,
  0 AS Punti_Tabellari,
  Left([MeetingAtleti].[Atleta], 22) AS Atleta1,
  Format([MinG1], "00")& " " & Format([SecG1], "00")& " " & Format([CentG1], "00")& " " AS TempoFrazione1,
  Yes AS Stafetta,
  MeetingStaffette.Regione,
  MeetingStaffette.DescPrimatoTxt,
  "" AS PrimatoCat,
  MeetingStaffette.Nazione,
  MeetingStaffette.Straniera,
  MeetingStaffette.Valida AS iGaraValida,
  MeetingStaffette.PuntiTabTxt
FROM
  MeetingStaffette
  INNER JOIN MeetingAtleti ON MeetingStaffette.CodiceAtleta1 = MeetingAtleti.CodiceAtleta
WHERE
  (
    (
      (MeetingStaffette.Piazzamento) <> 99
    )
    AND (
      (MeetingStaffette.EsitoGara) <> 2
    )
  );
