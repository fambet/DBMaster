SELECT
  QryRisultati.DataI,
  Format([Località], ">") AS LocalitàTxt,
  QryRisultati.Id,
  QryRisultati.IdGaraLocalità,
  Distanze.IdGara AS Gara,
  QryRisultati.GaraValida,
  QryRisultati.Piazzamento,
  QryRisultati.CodiceAtleta,
  Format([Atleta], ">") AS AtletaTxt,
  QryRisultati.AnnoNascita,
  Format([QryRisultati]![Sesso], ">") AS SessoTxt,
  QryRisultati.Categoria,
  Format(
    Mid([Società], 1, 25),
    ">"
  ) AS NomeSocietà,
  QryRisultati.TempoGaraTxt,
  QryRisultati.TempoGara,
  QryRisultati.GaraAustraliana,
  QryRisultati.Punteggio,
  QryRisultati.DescCategoria,
  "" AS Atleta1,
  "" AS TempoFrazione1,
  QryRisultati.Staffetta,
  QryRisultati.CodSocietà,
  QryRisultati.GaraTxtRisultati AS DescGara,
  QryRisultati.PuntiTab,
  Distanze.CodiceFin AS CodiceGara,
  QryRisultati.TrasferimentoFin,
  QryRisultati.Primato,
  QryRisultati.PiazzamentoTxt,
  QryRisultati.EsitoGara,
  QryRisultati.Registrazione
FROM
  (
    Distanze
    INNER JOIN QryRisultati ON Distanze.IdGara = QryRisultati.IdGara
  )
  INNER JOIN Categorie ON (
    QryRisultati.Sesso = Categorie.Sesso
  )
  AND (
    QryRisultati.AnnoNascita = Categorie.AnnoNascita
  )
WHERE
  (
    (
      (QryRisultati.EsitoGara) <> 2
    )
  )
ORDER BY
  QryRisultati.Piazzamento;
UNION
SELECT
  MeetingStaffette.DataI,
  Format([Località], ">") AS LocalitàTxt,
  MeetingStaffette.Id,
  MeetingStaffette.IdGaraLocalità,
  MeetingStaffette.IdGara AS Gara,
  MeetingStaffette.Valida AS GaraValida,
  MeetingStaffette.Piazzamento,
  MeetingStaffette.CodSocietà AS CodiceAtleta,
  "" AS AtletaTxt,
  "" AS AnnoNascita,
  Format([MeetingStaffette]![Sesso], ">") AS SessoTxt,
  MeetingStaffette.CategoriaStaffetta AS Categoria,
  Format(
    Mid([Società], 1, 25),
    ">"
  ) AS NomeSocietà,
  MeetingStaffette.TempoGaraTxt,
  MeetingStaffette.TempoStaffetta AS TempoGara,
  "" AS GaraAustraliana,
  MeetingStaffette.Punteggio,
  MeetingStaffette.DescCategoria,
  MeetingAtleti.Atleta AS Atleta1,
  Format([MinG1], "00")& "'" & Format([SecG1], "00")& """" & Format([CentG1], "00")& " " AS TempoFrazione1,
  Yes AS Staffetta,
  MeetingStaffette.CodSocietà,
  IIf(
    [MeetingStaffette]![Sesso] = "Z",
    Replace(
      [DescStaffetta], "Staffetta", "Mistaffetta"
    ),
    [DescStaffetta] & " " & [DescSesso]
  )& " " & [DescCategoria] AS DescGara,
  0 AS Puntitab,
  Distanze.CodiceFin AS CodiceGara,
  MeetingStaffette.TrasferimentoFin,
  MeetingStaffette.Primato,
  MeetingStaffette.PiazzamentoTxt,
  MeetingStaffette.EsitoGara,
  MeetingStaffette.Registrazione
FROM
  MeetingStaffette
  INNER JOIN MeetingAtleti ON MeetingStaffette.CodiceAtleta1 = MeetingAtleti.CodiceAtleta
WHERE
  (
    (
      (MeetingStaffette.EsitoGara) <> 2
    )
  );
