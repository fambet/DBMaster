SELECT
  MeetingIscrizioni.CodiceAtleta,
  MeetingAtleti.Atleta,
  [Vasca]![Vasca] AS Vasca,
  Categorie.Categoria,
  IIf(
    [GareLocalità]![IdGara] Like "aus*",
    0, [Categorie]![Categoria]
  ) AS CategoriaTxt,
  DescCategorie.DescCategoria,
  MeetingAtleti.Sesso,
  IIf(
    [DescSesso]![Desc] = "Mista", [DescSesso_1]![Desc],
    [DescSesso]![Desc]
  ) AS DescSesso,
  Società.Società,
  Distanze.Descrizione AS DescGara,
  GareLocalità.Turno,
  GareLocalità.GaraNum,
  MeetingAtleti.AnnoNascita,
  [Località]![Località] & " -- " & [LocalitàTurni]![DataI] & " - Turno " & [GareLocalità]![Turno] AS DescLocalita,
  Località.Località,
  Format([Min], "00")& "." & Format([Sec], "00")& "." & Format([Cent], "00") AS TempoIscrizioneTxt,
  IIf(
    [GareLocalità]![Sesso] = "z", [Distanze]![Descrizione],
    [Distanze]![Descrizione] & " " & [DescSesso]
  ) AS GaraTxtProgramma,
  "Gara " & [GareLocalità]![GaraNum] & " / Turno " & [GareLocalità]![Turno] AS GaraTurno,
  MeetingIscrizioni.Registrazione,
  MeetingIscrizioni.SerieCrono AS SerieCrono,
  MeetingIscrizioni.ProgressivoCronologico,
  MeetingIscrizioni.Corsia,
  MeetingIscrizioni.OrdinePartenza,
  " Serie " & [MeetingIscrizioni]![Serie] & " CRONO " & [MeetingIscrizioni]![SerieCrono] AS DescBatteria,
  0 AS Staffetta,
  GareLocalità.IdLocalità AS IdManifestazione
FROM
  Vasca
  INNER JOIN (
    Società
    INNER JOIN (
      (
        (
          DescSesso AS DescSesso_1
          INNER JOIN (
            DescCategorie
            INNER JOIN (
              Categorie
              INNER JOIN MeetingAtleti ON (
                Categorie.AnnoNascita = MeetingAtleti.AnnoNascita
              )
              AND (
                Categorie.TipoAtleta = MeetingAtleti.TipoAtleta
              )
              AND (
                Categorie.Sesso = MeetingAtleti.Sesso
              )
            ) ON DescCategorie.Categoria = Categorie.Categoria
          ) ON DescSesso_1.Sesso = MeetingAtleti.Sesso
        )
        INNER JOIN MeetingIscritti ON MeetingAtleti.CodiceAtleta = MeetingIscritti.CodiceAtleta
      )
      INNER JOIN (
        (
          Località
          INNER JOIN LocalitàTurni ON Località.IdLocalità = LocalitàTurni.IdLocalità
        )
        INNER JOIN (
          Distanze
          INNER JOIN (
            (
              (
                DescSesso
                INNER JOIN GareLocalità ON DescSesso.Sesso = GareLocalità.Sesso
              )
              INNER JOIN StampaCartelliniSelGara ON GareLocalità.IdGaraLocalità = StampaCartelliniSelGara.IdGaraLocalità
            )
            INNER JOIN MeetingIscrizioni ON GareLocalità.IdGaraLocalità = MeetingIscrizioni.IdGaraLocalità
          ) ON Distanze.IdGara = GareLocalità.IdGara
        ) ON (
          LocalitàTurni.Turno = GareLocalità.Turno
        )
        AND (
          LocalitàTurni.IdLocalità = GareLocalità.IdLocalità
        )
      ) ON (
        MeetingIscritti.IdLocalità = MeetingIscrizioni.IdLocalità
      )
      AND (
        MeetingIscritti.CodiceAtleta = MeetingIscrizioni.CodiceAtleta
      )
    ) ON Società.CodSocietà = MeetingAtleti.CodSocietà
  ) ON Vasca.IdVasca = GareLocalità.IdVasca
WHERE
  (
    (
      (Località.IdLocalità) = [forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    )
    AND (
      (MeetingIscrizioni.GaraAssente) = False
      AND MeetingIscrizioni.AssenzaOnLine = False
      AND MeetingIscrizioni.SerieCrono > 0
    )
  )
UNION
SELECT
  Staffette.CodSocietà AS CodiceAtleta,
  IIf(
    [DescStaffettone] <> "", [descstaffettone],
    "Staffetta"
  ) AS Atleta,
  "" AS Vasca,
  Staffette.CategoriaStaffetta AS Categoria,
  Staffette.CategoriaStaffetta AS CategoriaTxt,
  DescCategorie.DescCategoria,
  Staffette.Sesso,
  DescSesso.Desc AS DescSesso,
  Società.Società,
  IIf(
    [Staffette]![Sesso] = "Z",
    Replace(
      [Distanze]![Descrizione], "Staffetta",
      "Mistaffetta"
    ),
    [Distanze]![Descrizione]
  ) AS DescGara,
  GareLocalità.Turno,
  GareLocalità.GaraNum,
  DescCategorie.DescCategoria AS AnnoNascita,
  Località.Descrizione AS DescLocalità,
  Località.Località,
  Format([Min], "00")& "." & Format([Sec], "00")& "." & Format([Cent], "00") AS TempoIscrizioneTxt,
  IIf(
    [Staffette]![Sesso] = "Z",
    Replace(
      [Distanze]![Descrizione], "Staffetta",
      "Mistaffetta"
    ),
    [Distanze]![Descrizione]
  )& " " & IIf(
    [Staffette]![Sesso] = "Z", "", [DescSesso]
  ) AS GaraTxtProgramma,
  IIf(
    [Località]![Internazionale], "Event " & [GareLocalità]![GaraNum] & " / Turn #" & [GareLocalità]![Turno],
    "Gara " & [GareLocalità]![GaraNum] & " / Turno " & [GareLocalità]![Turno]
  ) AS GaraTurno,
  Staffette.Registrazione,
  [Staffette]![SerieCrono] AS SerieCrono,
  Staffette.OrdineTempoIscrizione AS ProgressivoCronologico,
  Staffette.Corsia,
  Staffette.OrdinePartenza,
  " Serie " & [Staffette]![Serie] & " CRONO " & [Staffette]![SerieCrono] AS DescBatteria,
  -1 AS Staffetta,
  GareLocalità.IdLocalità AS IdManifestazione
FROM
  Società
  INNER JOIN (
    LocalitàTurni
    INNER JOIN (
      DescCategorie
      INNER JOIN (
        Distanze
        INNER JOIN (
          DescSesso
          INNER JOIN (
            (
              StampaCartelliniSelGara
              INNER JOIN (
                Località
                INNER JOIN GareLocalità ON Località.IdLocalità = GareLocalità.IdLocalità
              ) ON StampaCartelliniSelGara.IdGaraLocalità = GareLocalità.IdGaraLocalità
            )
            INNER JOIN (
              Staffette
              INNER JOIN DescrizioneValidità ON Staffette.EsitoGara = DescrizioneValidità.Opzione
            ) ON GareLocalità.IdGaraLocalità = Staffette.IdGaraLocalità
          ) ON DescSesso.Sesso = Staffette.Sesso
        ) ON Distanze.IdGara = GareLocalità.IdGara
      ) ON DescCategorie.Categoria = Staffette.CategoriaStaffetta
    ) ON (
      LocalitàTurni.Turno = GareLocalità.Turno
    )
    AND (
      LocalitàTurni.IdLocalità = GareLocalità.IdLocalità
    )
  ) ON Società.CodSocietà = Staffette.CodSocietà
WHERE
  (
    (
      (Località.IdLocalità) = [Forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    )
    AND (
      (Staffette.GaraAssente) = False
      AND Staffette.AssenzaOnLine = False
      AND Staffette.SerieCrono > 0
    )
  );
